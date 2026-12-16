#!/bin/bash
set -e
cd "$(dirname "$0")/../.."
exec .venv/bin/python -m barco.admin.server --open
