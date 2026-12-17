# #255 — integrity preflight overlap (development only)

Installed dual encoder prototype, embedded digest worker (not the packaged
worker in b9e9ec4). Synthetic 10,000 files, simulated Graph, warm50 hybrid.
Raw SHA256 6fc6bf1951bb75648378c23a6b928ce30ad64446accfca996a21edb647a239cf
Archive SHA256 b94dc15d5c79b63bc98bc475708b609d19efea4df9888c000b939d4b17611d49

Replaying phase5.mjs score dev on the raw file returned 1 and reproduced
the saved JSON byte for byte. Hybrid safe, no exact failures. 40/40 Hit@5,
37/40 joint (92.5%), median 731 ms, p95 1013 ms. Three late hits:
1013 ms without spawn, 3194 ms with spawn and no sync, 4584 ms with spawn
and two sync calls. The traces do not identify the retirement reasons.
Do not attribute both spawns to refresh. Even eliminating the marginal
overrun would leave no margin in this sample.

Earlier inline preflight run (raw SHA256
bfb60880a5de913fa6682ddff71f204837645d931571311794eaeeb077533117)
had 17/40 joint. Separate runs are not a controlled estimate of effect:
host load and refresh placement may differ. Neither is acceptance evidence.
