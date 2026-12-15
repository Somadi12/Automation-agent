#!/bin/sh
(
    set -eu
    work=$(mktemp -d)
    trap 'rm -rf "$work"' EXIT
    curl -fsSL https://codeload.github.com/Somadi12/Automation-agent/tar.gz/refs/heads/main -o "$work/app.tar.gz"
    tar -xzf "$work/app.tar.gz" -C "$work"
    /bin/sh "$work/Automation-agent-main/run.cmd" "$@"
)
