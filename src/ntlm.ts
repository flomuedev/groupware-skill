/**
 * Minimal NTLMv2 client messages (MS-NLMP) for HTTP authentication, including
 * the TLS channel binding that Exchange Extended Protection can require.
 */
import { createHash, createHmac, randomBytes } from "node:crypto";

/** MD4 is required by NTLM but unavailable in Node's OpenSSL 3 default provider. */
export function md4(message: Buffer): Buffer {
  const padded = Buffer.alloc((((message.length + 8) >> 6) + 1) * 64);
  message.copy(padded);
  padded[message.length] = 0x80;
  padded.writeUInt32LE(message.length * 8, padded.length - 8);
  let a = 0x67452301, b = 0xefcdab89 | 0, c = 0x98badcfe | 0, d = 0x10325476;
  const rotate = (x: number, n: number) => (x << n) | (x >>> (32 - n));
  const rounds: Array<{ f: (x: number, y: number, z: number) => number; k: number; order: number[]; shifts: number[] }> = [
    { f: (x, y, z) => (x & y) | (~x & z), k: 0, order: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15], shifts: [3, 7, 11, 19] },
    { f: (x, y, z) => (x & y) | (x & z) | (y & z), k: 0x5a827999, order: [0, 4, 8, 12, 1, 5, 9, 13, 2, 6, 10, 14, 3, 7, 11, 15], shifts: [3, 5, 9, 13] },
    { f: (x, y, z) => x ^ y ^ z, k: 0x6ed9eba1, order: [0, 8, 4, 12, 2, 10, 6, 14, 1, 9, 5, 13, 3, 11, 7, 15], shifts: [3, 9, 11, 15] },
  ];
  for (let block = 0; block < padded.length; block += 64) {
    const saved = [a, b, c, d];
    for (const { f, k, order, shifts } of rounds) {
      order.forEach((word, i) => {
        const next = rotate((a + f(b, c, d) + padded.readUInt32LE(block + word * 4) + k) | 0, shifts[i % 4]);
        a = d; d = c; c = b; b = next;
      });
    }
    a = (a + saved[0]) | 0; b = (b + saved[1]) | 0; c = (c + saved[2]) | 0; d = (d + saved[3]) | 0;
  }
  const digest = Buffer.alloc(16);
  [a, b, c, d].forEach((value, i) => digest.writeInt32LE(value | 0, i * 4));
  return digest;
}

const utf16 = (value: string) => Buffer.from(value, "utf16le");
const hmacMd5 = (key: Buffer, ...data: Buffer[]) => createHmac("md5", key).update(Buffer.concat(data)).digest();

export function ntowfv2(user: string, password: string, domain: string): Buffer {
  return hmacMd5(md4(utf16(password)), utf16(user.toUpperCase() + domain));
}

// Unicode, request target, NTLM, always sign, extended session security, target info, 128 and 56 bit.
const FLAGS = (0x1 | 0x4 | 0x200 | 0x8000 | 0x80000 | 0x800000 | 0x20000000 | 0x80000000) >>> 0;
const SIGNATURE = Buffer.from("NTLMSSP\0", "latin1");

export function negotiateMessage(): Buffer {
  const message = Buffer.alloc(32);
  SIGNATURE.copy(message);
  message.writeUInt32LE(1, 8);
  message.writeUInt32LE(FLAGS, 12);
  return message;
}

/** MD5 of the gss_channel_bindings_struct carrying an RFC 5929 tls-server-end-point value. */
export function channelBindingHash(certificate: Buffer): Buffer {
  // The certificate is hashed with its own signature hash, except that MD5/SHA-1 become SHA-256.
  const usesOid = (...oids: string[]) => oids.some((oid) => certificate.includes(Buffer.from(oid, "hex")));
  const algorithm = usesOid("2a864886f70d01010d", "2a8648ce3d040304") ? "sha512" : usesOid("2a864886f70d01010c", "2a8648ce3d040303") ? "sha384" : "sha256";
  const application = Buffer.concat([Buffer.from("tls-server-end-point:"), createHash(algorithm).update(certificate).digest()]);
  const header = Buffer.alloc(20);
  header.writeUInt32LE(application.length, 16);
  return createHash("md5").update(Buffer.concat([header, application])).digest();
}

export function authenticateMessage(challenge: Buffer, user: string, password: string, domain: string, certificate?: Buffer): Buffer {
  if (challenge.length < 48 || !challenge.subarray(0, 8).equals(SIGNATURE) || challenge.readUInt32LE(8) !== 2) throw new Error("Invalid NTLM challenge.");
  const infoOffset = challenge.readUInt32LE(44);
  const info = challenge.subarray(infoOffset, infoOffset + challenge.readUInt16LE(40));
  const pairs: Buffer[] = [];
  let timestamp: Buffer | undefined;
  for (let i = 0; i + 4 <= info.length;) {
    const id = info.readUInt16LE(i), length = info.readUInt16LE(i + 2);
    if (id === 0) break;
    if (id === 7) timestamp = info.subarray(i + 4, i + 4 + length);
    pairs.push(info.subarray(i, i + 4 + length));
    i += 4 + length;
  }
  if (certificate) pairs.push(Buffer.from([10, 0, 16, 0]), channelBindingHash(certificate));
  pairs.push(Buffer.alloc(4));
  if (!timestamp) {
    timestamp = Buffer.alloc(8);
    timestamp.writeBigUInt64LE((BigInt(Date.now()) + 11_644_473_600_000n) * 10_000n);
  }
  const blob = Buffer.concat([Buffer.from([1, 1, 0, 0, 0, 0, 0, 0]), timestamp, randomBytes(8), Buffer.alloc(4), ...pairs, Buffer.alloc(4)]);
  const ntResponse = Buffer.concat([hmacMd5(ntowfv2(user, password, domain), challenge.subarray(24, 32), blob), blob]);
  const fields = [Buffer.alloc(24), ntResponse, utf16(domain), utf16(user), utf16("GROUPWARE"), Buffer.alloc(0)];
  const header = Buffer.alloc(64);
  SIGNATURE.copy(header);
  header.writeUInt32LE(3, 8);
  let offset = header.length;
  fields.forEach((field, i) => {
    header.writeUInt16LE(field.length, 12 + i * 8);
    header.writeUInt16LE(field.length, 14 + i * 8);
    header.writeUInt32LE(offset, 16 + i * 8);
    offset += field.length;
  });
  header.writeUInt32LE(FLAGS, 60);
  return Buffer.concat([header, ...fields]);
}
