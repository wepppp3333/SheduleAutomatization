#!/bin/bash
project_dir="$(cd "$(dirname "$0")/../.." && pwd -P)"
cd "$project_dir" || exit 1
if [[ ! -x .venv-max/bin/python ]]; then
    echo "Missing project .venv-max. See docs/MAX_OBSERVER.md."
    exit 1
fi
exec .venv-max/bin/python -m barco.observer.agent --allow-account-access "$@"
