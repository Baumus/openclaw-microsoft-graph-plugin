# Checking committed build outputs

After [development setup](../CONTRIBUTING.md#development-setup), run
`npm run check:artifacts` from the root of a trusted checkout with tar.
It runs code from **HEAD**, not staged, modified or untracked inputs. Commit
the candidate locally first. No clean working tree or reset is necessary.

The check extracts the same Git archive twice outside the checkout, installs
the committed lock once with offline npm ci (no install hooks), and shares
that temporary dependency tree between builds. If the npm cache is cold,
run the normal locked setup first. A locally installed stable host is not
the reference. Use the Node 26 lockfile lane for authoritative comparisons.
At this revision package-lock.json resolves TypeScript 7.0.2, esbuild
0.28.2 and OpenClaw 2026.11.10.

| Compared output | Source and generator in npm run plugin:build |
| --- | --- |
| dist/index.js | TypeScript checks src/ via tsconfig.json; esbuild bundles src/index.ts and its imports as Node 24 ESM with external packages. |
| dist/control-ui/&lt;hash&gt;/index.js | package.json openclaw.controlUi selects src/control-ui.ts and its imports. The locked OpenClaw plugins build CLI emits the addressed bundle via scripts/build-plugin.mjs. |
| openclaw.plugin.json | The same CLI reads dist/index.js and existing authored metadata, regenerating fields including the schema and UI entry. The wrapper requires a valid prior entry, not its file. |
| package.json | Authored package settings and scripts are inputs; the same CLI refreshes package metadata. Both JSON files are checked for byte stability, not independently reconstructed authored values. |

Each build starts without dist/. Both builds must agree before the check
compares their output with the original snapshot. No normalization or
ignored hashes: missing means generated but absent from HEAD, stale means
committed but no longer generated, altered means unequal bytes. Inspect
the source, regenerate with the locked build and review the diff, including
obsolete paths and newly generated files (dist/ is ignored by default).
Commit the reviewed changes and rerun. A successful check prints the SHA
and file count. No nondeterminism is expected with this toolchain.

Run `npm test -- scripts/check-artifacts.test.mjs` for the synthetic drift
regression. Still run `npm run verify`: its post-build check and
scripts/check-package-contents.mjs validate the rebuilt plugin and packed
file list, not the original committed bytes.
