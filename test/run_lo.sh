#!/bin/bash
# Install the built .oxt in a throwaway profile, start LibreOffice on a virtual screen, run the checks.
# LO=<program folder> tests another version (~/opt/lo-old/*/opt/*/program). GUI=1 also clicks through the real menu and dialogs.
set -uo pipefail
cd "$(dirname "$0")"; O="$PWD/out/${NAME:-installed}"; rm -rf "$O"; mkdir -p "$O/work"; P="$O/profile"; pipe=ip$$
B=${LO:+$LO/}
mkfifo "$O/disp"; exec 3<>"$O/disp"
Xvfb -displayfd 3 -screen 0 1280x860x24 >/dev/null 2>&1 & X=$!
read -r -t 20 -u 3 disp || { kill $X; exit 1; }; disp=:$disp
"${B}unopkg" add -s -f "-env:UserInstallation=file://$P" ../dist/*.oxt || { kill $X; exit 1; }
until DISPLAY=$disp xdotool getdisplaygeometry >/dev/null 2>&1; do sleep .1; done
DISPLAY=$disp dbus-run-session -- xfwm4 --compositor=off >/dev/null 2>&1 &
DISPLAY=$disp SAL_USE_VCLPLUGIN=${VCL:-gtk3} GDK_BACKEND=x11 WAYLAND_DISPLAY= "${B}soffice" "-env:UserInstallation=file://$P" --norestore --nologo --nofirststartwizard "--accept=pipe,name=$pipe;urp;" --calc >"$O/soffice.log" 2>&1 & L=$!
# Each version needs its own Python: the 26.8 bridge crashes 24.8 and 25.2 on any new Writer document.
PY=python3; [ -z "${LO:-}" ] || PY="$LO/python"
rc=0
[ -n "${GUIONLY:-}" ] || timeout 300 "$PY" test_lo.py $pipe "$O/work" || rc=1
if [ -n "${GUI:-}" ]; then DISPLAY=$disp timeout 150 "$PY" gui.py $pipe "${DEMO:-$O/work}" || rc=1; fi
pkill -f -- "-env:UserInstallation=file://$P"; kill $L $X 2>/dev/null
exit $rc
