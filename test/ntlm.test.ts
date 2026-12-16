import assert from "node:assert/strict";
import test from "node:test";

import { authenticateMessage, md4, ntowfv2 } from "../src/ntlm.ts";

test("MD4 matches the RFC 1320 vectors", () => {
  assert.equal(md4(Buffer.alloc(0)).toString("hex"), "31d6cfe0d16ae931b73c59d7e0c089c0");
  assert.equal(md4(Buffer.from("abc")).toString("hex"), "a448017aaf21d8525fc10ae87aa6729d");
  assert.equal(md4(Buffer.from("12345678901234567890123456789012345678901234567890123456789012345678901234567890")).toString("hex"), "e33b4ddc9c38f2199c3e7b164fcc0536");
});

test("NTOWFv2 matches the MS-NLMP vector", () => {
  assert.equal(ntowfv2("User", "Password", "Domain").toString("hex"), "0c868a403bfd7a93a3001ef22ef02e3f");
});

test("rejects a malformed NTLM challenge", () => {
  assert.throws(() => authenticateMessage(Buffer.from("nonsense"), "u", "p", "d"), /Invalid NTLM challenge/);
});
