import { expect, it } from "vitest";
import { bindOutlookMcpPeer } from "./mail-assignment-mcp-peer.js";

const pin = Array(32).fill("a2").join(":");
const other = Array(32).fill("b3").join(":");
const peer = { authorized: true, getPeerCertificate: () => ({ fingerprint256: pin }) };
const signal = new AbortController().signal;

it("requires both a verified TLS chain and the exact wake certificate", () => {
  expect(() => bindOutlookMcpPeer(peer, signal, () => [other])).toThrow("outlook_mcp_peer_not_authorized");
  expect(() => bindOutlookMcpPeer({ ...peer, authorized: false }, signal, () => [pin])).toThrow("outlook_mcp_peer_not_authorized");
  expect(() => bindOutlookMcpPeer(peer, signal, () => [pin.toUpperCase()])).not.toThrow();
});

it("checks certificate rotation and service stop at each boundary", () => {
  let pins = [pin];
  const controller = new AbortController();
  const authority = bindOutlookMcpPeer(peer, controller.signal, () => pins);
  pins = [other];
  expect(authority.assertCurrent).toThrow("outlook_mcp_peer_not_authorized");
  pins = [pin];
  controller.abort();
  expect(authority.assertCurrent).toThrow();
});
