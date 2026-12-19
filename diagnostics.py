import json
import logging
from logging.handlers import RotatingFileHandler
from datetime import datetime, timezone
from pathlib import Path


ALLOWED_FRAMES = {"app.py", "project_storage.py", "diagnostics.py", "billing_2027.py"}


class Diagnostics:
    def __init__(self, directory, version):
        self.directory = Path(directory)
        self.version = version
        self.logger = logging.Logger("VerhinderungspflegeDesktop")
        try:
            self.directory.mkdir(parents=True, exist_ok=True)
            self.logger.addHandler(RotatingFileHandler(self.directory / "programm.log", maxBytes=262144, backupCount=2, encoding="utf-8"))
        except OSError:
            self.logger.addHandler(logging.NullHandler())

    def report(self, event, error, trace=None):
        frames = []
        trace = trace or error.__traceback__
        while trace:
            code = trace.tb_frame.f_code
            module = Path(code.co_filename).name
            if module in ALLOWED_FRAMES:
                frames.append(f"{module}:{code.co_name}:{trace.tb_lineno}")
            trace = trace.tb_next
        # Exception messages, paths, input values and customer data are excluded.
        report = {
            "zeit_utc": datetime.now(timezone.utc).isoformat(timespec="seconds"),
            "version": self.version,
            "ereignis": event,
            "fehlertyp": type(error).__name__,
            "programmstellen": frames[-8:],
        }
        payload = json.dumps(report, ensure_ascii=False)
        self.logger.error("%s", payload)
