#!/bin/bash
script_path="$0"
if [[ -L "$script_path" ]]; then script_path="$(readlink "$script_path")"; fi
exec "$(cd "$(dirname "$script_path")" && pwd -P)/scripts/macos/Запустить Barco Bot.command" "$@"
