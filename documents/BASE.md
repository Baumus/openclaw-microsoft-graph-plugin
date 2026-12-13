# Public Debian 13 base for the document worker

This is a way to **create** the local office base required by [FORMATS.md](FORMATS.md).
It does not require a private image or registry account. Use only on a trusted
single-operator Linux amd64 host with rootless Podman, cgroup v2, working
container DNS/networking, and room for both images and temporary build layers.
Installing the plugin alone does not grant document execution or publishing
approval. Provisioning is an operator opt-in, not a change to normal exec policy.

## Manual reproduction

From the repository root, as the unprivileged operator, in Bash. The following
uses no tags, host package imports, mounts, registry credentials or forwarded
proxy settings. The public pull is by platform manifest digest. Podman needs
direct HTTPS access to Docker Hub and its blob delivery endpoints, Debian
Snapshot and files.pythonhosted.org. Only base provisioning needs networked
RUN steps; ADD downloads are made by the builder, even with `--network=none`.

```bash
set -euo pipefail
pm() {
  env -i PATH=/usr/bin:/bin HOME="$HOME" XDG_RUNTIME_DIR="$XDG_RUNTIME_DIR" /usr/bin/podman "$@"
}
test "$(id -u)" -ne 0
test "$(pm info --format '{{.Host.Security.Rootless}} {{.Host.Arch}} {{.Host.CgroupsVersion}}')" = 'true amd64 v2'
debian=docker.io/library/debian@sha256:ab3b3c8c5159eebfca4376430132d53c4d425f869c765ecbe47177a030da575d
printf '%s' '{"auths":{}}' | pm pull --authfile=/dev/stdin --tls-verify=true "$debian"
build() {
  pm build --quiet --force-rm --pull=never --tls-verify=true --http-proxy=false "$@" documents
}
check_id() {
  [[ "$1" =~ ^[0-9a-f]{64}$ ]] || return 1
  test "$(pm image inspect "$1" --format '{{.Id}}')" = "$1"
}
base=$(build -f documents/Containerfile.base)
base=${base#sha256:}
check_id "$base"
printf 'OFFICE_BASE_ID=%s\n' "$base"
worker=$(build --network=none --build-arg "OFFICE_BASE_ID=$base" -f documents/Containerfile)
worker=${worker#sha256:}
check_id "$worker"
printf 'Worker image ID: %s\n' "$worker"
```

Record the inspected IDs, retain the approved image archive and package
inventory, and verify a synthetic run and independent validation under the
[worker restrictions](FORMATS.md) before activation. Use only the worker
ID at runtime. Never pass a document or macro to the build. Use the existing
macro-disabled office helper for conversions. If any check fails, keep the
previous approved worker selected. For rollback, select and reverify its local
ID; never substitute a mutable tag or prune shared image storage.

## Input pins and updates

- The FROM digest is the Linux amd64 image listed by
  [Docker Official Images for Debian trixie-slim](https://hub.docker.com/v2/repositories/library/debian/tags/trixie-slim),
  not the moving tag or an index digest.
- Both Debian archives are frozen at `20261208T000000Z`. The slim image
  lacks CA roots, so Podman fetches a SHA-256-pinned Debian certificate
  package over verified HTTPS. Only its extracted roots bootstrap HTTPS APT;
  no package scripts run from that download.
- APT checks Debian signatures using the image's archive keyring. The build
  independently checks both InRelease SHA-256 hashes **before installation**.
  Only the frozen security archive omits the rolling Valid-Until freshness
  check because historical security metadata expires. This is not a live
  update feed. TLS, signatures, and package hash checks remain mandatory.
  No fallback mirror or unsigned source is configured.
- The pins reproduce inputs, not necessarily byte-identical image IDs:
  package scripts, timestamps and builder versions can vary. Refresh the
  manifest, both snapshot timestamps, certificate package and hashes together
  after security review. Rebuild and retest, including the separately locked
  wheels. Missing downloads, rate limits, expired signing keys or a checksum
  mismatch must stop setup rather than weaken verification.

## Private staging regression

On a supported host, run `sh scripts/test-private-document-build.sh` from the
source repository root. This opt-in test uses the same public downloads and
disk space as provisioning. It stages private files (0600), runs the real
installer and prints the image ID only after the non-root workbook self-test
and independent validation succeed. It does not activate the plugin.
