#!/usr/bin/env bash
# Spin up the full Hermes 365 test environment (mock Entra/Graph + Hermes + real Bifrost)
# and run the end-to-end suite.
#
#   ./testenv/run.sh            # fresh stack, run e2e, leave it running for exploration
#   ./testenv/run.sh --down     # ...and tear it down afterwards
#
# Env:
#   NODE_IMAGE   base image for builds (default node:22-alpine; e.g. mirror.gcr.io/library/node:22-alpine)
#   BIFROST_TAG  Bifrost image tag (default latest)
#   EXTRA_CA     path to an extra CA bundle for npm during docker builds (TLS-inspecting proxies)
set -euo pipefail
cd "$(dirname "$0")"
export NODE_IMAGE="${NODE_IMAGE:-node:22-alpine}"

build() { # $1 dockerfile  $2 tag
  local args=(--build-arg NODE_IMAGE -f "$1" -t "$2")
  [[ -n "${EXTRA_CA:-}" ]] && args+=(--network host --secret "id=extra_ca,src=${EXTRA_CA}")
  docker build "${args[@]}" ..
}

echo "==> Building images"
build ../Dockerfile hermes365:local
build Dockerfile.mock hermes365-mock:local

echo "==> Starting fresh stack"
docker compose down --remove-orphans >/dev/null 2>&1 || true
docker compose pull bifrost || echo "warning: could not pull Bifrost; using the locally cached image"
docker compose up -d --no-build mock-m365 hermes bifrost

echo "==> Running end-to-end suite"
status=0
docker compose --profile test run --rm tester || status=$?

if [[ "${1:-}" == "--down" ]]; then
  docker compose down --remove-orphans
else
  cat <<MSG

Stack is still running:
  Bifrost UI      http://localhost:8080   (admin / hermes-testenv-admin)
  Hermes          http://localhost:8081   (GET / for config summary)
  Mock Entra/Graph http://localhost:9000  (GET /_mock/state)
Add "127.0.0.1 mock-m365 hermes bifrost" to /etc/hosts to click through sign-ins in a browser.
Tear down with: docker compose -f testenv/docker-compose.yml down
MSG
fi
exit $status
