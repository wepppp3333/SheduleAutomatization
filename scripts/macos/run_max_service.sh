#!/bin/bash
set -e
cd "$(dirname "$0")/../.."
exec .venv-max/bin/python -m barco.observer.agent --service --allow-account-access
