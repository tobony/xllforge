#!/bin/sh
# Serve this repository read-only over dumb HTTP so a Windows dev VM on the
# LAN can `git clone` / `git fetch` it. Development helper, not for the internet.
# Usage: scripts/serve-git.sh [bind-address] [port]
set -eu
root=$(git rev-parse --show-toplevel)
bind=${1:-127.0.0.1}
port=${2:-18923}
printf '#!/bin/sh\nexec git update-server-info\n' > "$root/.git/hooks/post-commit"
chmod +x "$root/.git/hooks/post-commit"
git -C "$root" update-server-info
cd "$root/.git"
exec python3 -m http.server "$port" --bind "$bind"
