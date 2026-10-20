#!/bin/bash
# Run the helpdesk on this machine (localhost only), with the local decoders.
cd "$(dirname "$0")"
export FH_CADMPEG_INVENTOR=${FH_CADMPEG_INVENTOR:-$HOME/Documents/GitHub/cadmpeg/target/release/cadmpeg}
export FH_CADMPEG_F3D=${FH_CADMPEG_F3D:-$HOME/Documents/GitHub/cadmpeg-f3d-history/target/release/cadmpeg}
export FH_SOLIDCRAFT_CLI=${FH_SOLIDCRAFT_CLI:-$HOME/.local/bin/solidcraft-cli}
export FH_BASE_URL=${FH_BASE_URL:-https://ray-aurora.tail2663b7.ts.net:10000}
exec ./target/release/fixture-helpdesk "${@:-serve}"
