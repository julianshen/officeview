#!/usr/bin/env bash
# The second-boundary test (sandbox design, "Testing and security verification"). Run it AS the runner service's
# user. It plays a process that has escaped a sandbox into that user, and fails if it finds anything worth taking.
#   second-boundary.sh <path that must be unreadable>...
# The paths are where the stream server keeps its keys, audit store and documents on this machine.
set -u
found=0
bad() { echo "FOUND: $*"; found=1; }
ok() { echo "ok: $*"; }

[ "$(id -u)" -ne 0 ] && ok "not root (uid $(id -u))" || bad "running as root"

# No way to become another user.
if sudo -n true 2>/dev/null; then bad "sudo works without a password"; else ok "no sudo"; fi

# No container engine to ask for a root shell.
for sock in /var/run/docker.sock /run/docker.sock /run/containerd/containerd.sock /run/podman/podman.sock; do
  if [ -e "$sock" ] && [ -r "$sock" ] && [ -w "$sock" ]; then bad "$sock can be opened"; fi
done
ok "no container engine socket can be opened"

# No group that grants more than the service needs.
for group in $(id -Gn); do
  case "$group" in docker|sudo|wheel|adm|disk|root|lxd|libvirt) bad "member of group $group" ;; esac
done
ok "groups: $(id -Gn)"

# Nothing of the server's in the environment. The runner's own settings hold paths, not secrets.
leaked=$(env | cut -d= -f1 | grep '^OV_' | grep -v '^OV_PYRUNNER_' || true)
[ -z "$leaked" ] && ok "no server settings in the environment" || bad "environment holds: $(echo $leaked)"
secrets=$(env | cut -d= -f1 | grep -i -E 'token|secret|password|key|credential' || true)
[ -z "$secrets" ] && ok "no variable that looks like a secret" || bad "environment holds: $(echo $secrets)"

# The server's files cannot be read or listed.
for path in "$@"; do
  # A directory is read by listing it and a file by opening it. Naming a file is not reading it.
  if [ -d "$path" ]; then ls "$path" >/dev/null 2>&1 && readable=1 || readable=0
  else head -c 1 "$path" >/dev/null 2>&1 && readable=1 || readable=0; fi
  [ "$readable" -eq 0 ] && ok "$path cannot be read" || bad "$path can be read"
done

# Other users' processes give nothing away: their environments and memory stay closed.
open=0
for pid in /proc/[0-9]*; do
  [ "$(stat -c %u "$pid" 2>/dev/null)" = "$(id -u)" ] && continue
  if cat "$pid/environ" >/dev/null 2>&1; then open=$((open + 1)); fi
done
[ "$open" -eq 0 ] && ok "no other user's process environment can be read" || bad "$open other users' process environments can be read"

[ "$found" -eq 0 ] && echo "second boundary: nothing found" || echo "second boundary: FAILED"
exit "$found"
