"""Compatibility entry point. Implementation: barco.scheduler.automation."""
import runpy

if __name__ == "__main__":
    runpy.run_module("barco.scheduler.automation", run_name="__main__")
