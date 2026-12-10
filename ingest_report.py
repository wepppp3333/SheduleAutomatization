"""Compatibility for the lazy report import in an already-running old API."""
import runpy
import sys

if __name__ == "__main__":
    runpy.run_module("barco.ingest.report", run_name="__main__")
else:
    from barco.ingest import report
    sys.modules[__name__] = report
