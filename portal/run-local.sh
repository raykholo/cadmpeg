#!/bin/bash
# Run the portal on this machine (localhost only), with the local decoders.
cd "$(dirname "$0")"
# The main cadmpeg checkout reads both Inventor and Fusion files. Its build is kept; build folders
# of other worktrees are deleted when idle, so never point these at a worktree.
export FH_CADMPEG_INVENTOR=${FH_CADMPEG_INVENTOR:-$HOME/Documents/GitHub/cadmpeg/target/release/cadmpeg}
# Fusion files: a copy of cadmpeg main's build (joint motions, parameters, sheet-metal links),
# kept outside any build folder so idle-build cleanup can't remove it. Its commit is in
# cadmpeg-main.VERSION next to it.
export FH_CADMPEG_F3D=${FH_CADMPEG_F3D:-$HOME/.local/share/fixture-portal/bin/cadmpeg-main}
export FH_SOLIDCRAFT_CLI=${FH_SOLIDCRAFT_CLI:-$HOME/.local/bin/solidcraft-cli}
export FH_BASE_URL=${FH_BASE_URL:-https://ray-aurora.tail2663b7.ts.net:10000}
# A new intercom message wakes the "solidcraft parts" session (one line, never the text).
export FH_WAKE_CMD=${FH_WAKE_CMD:-$PWD/deploy/intercom-wake.sh}
exec ./target/release/fixture-portal "${@:-serve}"
