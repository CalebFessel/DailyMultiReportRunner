"""Samsara Function entrypoint. Handler: function.main

Mirrors out-of-service vehicle status from Traumasoft into Samsara.

Event parameters (configured in the Function editor, all optional):
    dryRun                       "true" to compute changes without writing
    SamsaraFunctionLoggerLevel   DEBUG | INFO | WARN | ERROR  (default INFO)
    SamsaraFunctionLoggerIsJsonOut  "true" for structured log output

Secrets (configured in the Function editor, all required):
    TRAUMASOFT_API_KEY
    TRAUMASOFT_API_SECRET
    SAMSARA_API_TOKEN
"""

from samsarafnlogs import setup_logger_once, log
from samsarafnregion import get_region
from samsarafnsecrets import get_secrets

from oossync.sync import SafetyGuardTripped, load_config, run_sync


def _truthy(value) -> bool:
    return str(value).strip().lower() in ("1", "true", "yes", "on")


def main(params, _context):
    setup_logger_once(params or {})

    dry_run = _truthy((params or {}).get("dryRun", "false"))

    config = load_config()
    secrets = get_secrets()

    # Resolve the Samsara host from the Function's own region rather than hardcoding,
    # so the same bundle works in us / eu / ca.
    base_url = get_region().to_api_url()

    try:
        summary = run_sync(
            config=config,
            secrets=secrets,
            log=log,
            dry_run=dry_run,
            samsara_base_url=base_url,
        )
    except SafetyGuardTripped as exc:
        # Surface as a failed run so the guard is visible in the Functions UI
        # rather than looking like a quiet success.
        log(f"Aborted before any writes: {exc}", level="ERROR")
        raise

    if summary["failed"]:
        log(f"{summary['failed']} write(s) failed.", level="ERROR")
        raise RuntimeError(f"{summary['failed']} Samsara write(s) failed; see logs above.")

    log(summary)
    return summary
