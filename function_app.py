import json
import logging

import azure.functions as func

from sharepoint_job import main


app = func.FunctionApp()


@app.queue_trigger(
    arg_name="message",
    queue_name="report-jobs",
    connection="AzureWebJobsStorage",
)
def GenerateReport(message: func.QueueMessage) -> None:
    try:
        raw_message = message.get_body().decode("utf-8")
        payload = json.loads(raw_message)

        project_id = str(
            payload.get("project_id") or ""
        ).strip()

        item_id = payload.get("item_id")

        if not project_id:
            raise ValueError(
                "Queue-Nachricht enthält keine project_id."
            )

        logging.info(
            "Queue-Auftrag gestartet: project_id=%s, item_id=%s",
            project_id,
            item_id,
        )

        main(project_id=project_id)

        logging.info(
            "Queue-Auftrag erfolgreich abgeschlossen: %s",
            project_id,
        )

    except json.JSONDecodeError as exc:
        logging.exception(
            "Queue-Nachricht enthält kein gültiges JSON."
        )
        raise ValueError(
            "Queue-Nachricht enthält kein gültiges JSON."
        ) from exc

    except Exception:
        logging.exception(
            "Fehler bei der Queue-basierten Gutachtenerstellung."
        )
        raise


@app.timer_trigger(
    schedule="0 0 20 * * *",
    arg_name="timer",
    run_on_startup=False,
    use_monitor=True,
)
def ReportFallbackTimer(
    timer: func.TimerRequest,
) -> None:
    if timer.past_due:
        logging.warning(
            "Der tägliche Fallback-Timer ist verspätet."
        )

    logging.info(
        "Tägliche Fallback-Suche gestartet."
    )

    try:
        main()

        logging.info(
            "Tägliche Fallback-Suche erfolgreich abgeschlossen."
        )

    except Exception:
        logging.exception(
            "Fehler bei der täglichen Fallback-Suche."
        )
        raise