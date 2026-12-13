#!/bin/sh
# Opt-in integration test: builds local images using the documented public sources.
# Run from the repository root on a supported rootless Podman host.
set -eu
umask 077
stage=$(mktemp -d)
trap 'rm -rf -- "$stage"' EXIT
cp documents/Containerfile documents/Containerfile.base documents/*.py documents/*.mjs documents/wheels.lock "$stage/"
test "$(stat -c %a "$stage/run.py")" = 600
# setup exits successfully even for a structured failure. Check its receipt.
env -i PATH=/usr/bin:/bin /usr/bin/node "$stage/setup.mjs" install |
  /usr/bin/node --input-type=module -e '
    import { readFileSync } from "node:fs";
    const reply = JSON.parse(readFileSync(0, "utf8"));
    if (!/^[a-f0-9]{64}$/.test(reply.image)) throw Error(reply.reason || "setup failed");
    console.log(reply.image);
  '
