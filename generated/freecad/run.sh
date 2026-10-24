#!/usr/bin/env bash
# CC0-1.0. Run our script in the selected read-only FreeCAD distribution.
set -euo pipefail
if [[ $# -lt 2 ]]; then
  echo 'Usage: run.sh <0.21.2|1.0.2|1.1.4> <script.py> [args]' >&2
  exit 2
fi
version=$1
case "$version" in 0.21.2|1.0.2|1.1.4) ;; *) echo "Unsupported version: $version" >&2; exit 2;; esac
runner_root="${FREECAD_RUNNERS:-$HOME/.local/share/freecad-runners}"
export FREECAD_RUNNERS="$runner_root"
export FCGEN_SHEETMETAL_DIR="$runner_root/addons/SheetMetal"
runner="$runner_root/$version/squashfs-root/usr/bin/freecadcmd"
root=$(cd -- "$(dirname -- "$0")/../.." && pwd)
script=$(realpath -- "$2")
shift 2
mkdir -p "$root/generated/.tmp"
scratch=$(mktemp -d "$root/generated/.tmp/freecad-$version.XXXXXXXX")
trap 'rm -rf -- "$scratch"' EXIT
export HOME="$scratch/home" XDG_CONFIG_HOME="$scratch/config" XDG_CACHE_HOME="$scratch/cache" XDG_DATA_HOME="$scratch/data" XDG_STATE_HOME="$scratch/state" XDG_RUNTIME_DIR="$scratch/runtime"
mkdir -p "$HOME" "$XDG_CONFIG_HOME" "$XDG_CACHE_HOME" "$XDG_DATA_HOME" "$XDG_STATE_HOME" "$XDG_RUNTIME_DIR"
chmod 700 "$XDG_RUNTIME_DIR"
# Register the supplied read-only add-on as an installed user module in this
# isolated profile. This also permits native FeaturePython proxy restoration.
if [[ -d "$FCGEN_SHEETMETAL_DIR" ]]; then
  case "$version" in
    1.1.4) user_mod="$XDG_DATA_HOME/FreeCAD/v1-1/Mod" ;;
    *) user_mod="$XDG_DATA_HOME/FreeCAD/Mod" ;;
  esac
  mkdir -p "$user_mod"
  ln -s -- "$FCGEN_SHEETMETAL_DIR" "$user_mod/SheetMetal"
fi
unset DISPLAY WAYLAND_DISPLAY
export QT_QPA_PLATFORM=offscreen LIBGL_ALWAYS_SOFTWARE=1 QT_OPENGL=software
export PYTHONDONTWRITEBYTECODE=1
export OMP_NUM_THREADS=1 OPENBLAS_NUM_THREADS=1 MKL_NUM_THREADS=1
export FCGEN_SCRIPT="$script" FCGEN_STATUS="$scratch/status" FCGEN_VERSION="$version"
python3 - "$scratch/args.json" "$@" <<'PY'
import json, sys
with open(sys.argv[1], 'w') as f:
    json.dump(sys.argv[2:], f)
PY
export FCGEN_ARGS="$scratch/args.json"
cat > "$scratch/bootstrap.py" <<'PY'
import os, sys, json, traceback
sys.dont_write_bytecode = True
try:
    import FreeCAD as App
    output = App.ParamGet('User parameter:BaseApp/Preferences/OutputWindow')
    for kind in ['Error', 'Warning', 'NormalMessage', 'LogMessage']:
        output.SetBool('checkShowReportViewOn'+kind, False)
    target = os.environ['FCGEN_SCRIPT']
    sys.argv = [target] + json.load(open(os.environ['FCGEN_ARGS']))
    sys.path.insert(0, os.path.dirname(target))
    exec(compile(open(target, 'rb').read(), target, 'exec'), {'__name__': '__main__', '__file__': target})
except SystemExit as exc:
    result = exc.code if isinstance(exc.code, int) else (0 if exc.code is None else 1)
except BaseException:
    traceback.print_exc()
    result = 1
else:
    result = 0
# The offscreen GUI view providers are needed for native face colours. Avoid
# Qt/Coin teardown without a GL context, after the script has saved its files.
open(os.environ['FCGEN_STATUS'], 'w').write(str(result))
sys.stdout.flush()
sys.stderr.flush()
os._exit(result)
PY
nice -n 10 "$runner" "$scratch/bootstrap.py" < /dev/null
[[ -f "$scratch/status" ]] || { echo 'FreeCAD did not finish the script' >&2; exit 1; }
exit "$(cat "$scratch/status")"
