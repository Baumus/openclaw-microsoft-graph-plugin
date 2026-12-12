import { timingSafeEqual } from "node:crypto";

type Peer = { authorized: boolean; getPeerCertificate(): { fingerprint256?: string } };

function fingerprint(raw: string | undefined) {
  return raw && /^(?:[\da-f]{2}:){31}[\da-f]{2}$/i.test(raw)
    ? Buffer.from(raw.replaceAll(":", ""), "hex") : undefined;
}

/** TLS verifies the chain, and the live pin set authorizes this exact peer
 * for wake only. Neither grants authority over an Outlook assignment. */
export function bindOutlookMcpPeer(
  peer: Peer, signal: AbortSignal, currentPins: () => readonly string[],
) {
  const actual = fingerprint(peer.authorized ? peer.getPeerCertificate()?.fingerprint256 : undefined);
  const assertCurrent = () => {
    signal.throwIfAborted();
    if (!actual || !currentPins().some(raw => {
      const expected = fingerprint(raw);
      return expected !== undefined && timingSafeEqual(actual, expected);
    })) throw Error("outlook_mcp_peer_not_authorized");
  };
  assertCurrent();
  return { signal, assertCurrent };
}
