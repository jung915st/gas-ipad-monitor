#!/usr/bin/env bash
# Deploy on obsv01: pull from GitHub, run the tests, then upload with clasp.
#   tools/deploy.sh            pull + tests + list the files clasp would upload (no upload)
#   tools/deploy.sh --push     pull + tests + clasp push (the menu and test deployment use it at once)
#   tools/deploy.sh --deploy   --push, then point the dashboard web app deployment at a new version
# The web app serves a fixed version, so the dashboard and collector only see changes after --deploy.
# The deployment ID lives in .deployment-id (not in git); list it with: clasp.sh list-deployments
# clasp runs through netmon's wrapper (throw-away node container, credentials in ~/.clasp-home).
set -euo pipefail
cd "$(dirname "$0")/.."
CLASP="${CLASP_SH:-/opt/stacks/netmon/tools/clasp.sh}"
MODE="${1:-}"
[ -f .clasp.json ] || { echo "missing .clasp.json - copy .clasp.json.example and set scriptId"; exit 1; }
if [ "$MODE" = "--deploy" ] && [ ! -s .deployment-id ]; then
  echo "missing .deployment-id - put the web app deployment ID in it"; exit 1
fi

echo "== 1/3 git pull"
git pull --ff-only

echo "== 2/3 tests (node:22-alpine)"
docker run --rm --user "$(id -u):$(id -g)" -v "$PWD":/w -w /w node:22-alpine node test/run-tests.js

echo "== 3/3 clasp"
export CLASP_WORKDIR="$PWD"
"$CLASP" show-file-status
case "$MODE" in
  --push|--deploy)
    "$CLASP" push --force   # non-interactive: clasp otherwise skips when appsscript.json changed
    echo "pushed $(git log -1 --format='%h %s')"
    ;;
  "") echo "dry run only - run with --push or --deploy to upload" ;;
  *) echo "unknown option $MODE"; exit 1 ;;
esac
if [ "$MODE" = "--deploy" ]; then
  VERSION_TEXT="$(sed -n "s/^const APP_VERSION = '\(.*\)';/\1/p" Config.gs) $(git log -1 --format=%h)"
  "$CLASP" update-deployment "$(tr -d '[:space:]' < .deployment-id)" -d "$VERSION_TEXT"
  echo "web app deployment now runs $VERSION_TEXT"
fi
