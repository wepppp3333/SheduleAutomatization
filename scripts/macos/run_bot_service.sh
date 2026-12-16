#!/bin/bash
set -e
cd "$(dirname "$0")/../.."
set -a
source .env
set +a
exec .venv/bin/python -m barco.bot.telegram
