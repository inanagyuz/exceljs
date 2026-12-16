const {sha512} = require('@noble/hashes/sha2');

exports.getHashes = () => ['sha512'];
exports.createHash = () => {
  const hash = sha512.create();
  return {
    update: data => hash.update(data),
    digest: () => Buffer.from(hash.digest()),
  };
};
exports.randomBytes = size => globalThis.crypto.getRandomValues(Buffer.alloc(size));
exports.randomUUID = () => {
  if (globalThis.crypto.randomUUID) return globalThis.crypto.randomUUID();
  // randomUUID is restricted to secure contexts, getRandomValues is not.
  const bytes = exports.randomBytes(16);
  bytes[6] = (bytes[6] & 0x0f) | 0x40;
  bytes[8] = (bytes[8] & 0x3f) | 0x80;
  return [bytes.slice(0, 4), bytes.slice(4, 6), bytes.slice(6, 8), bytes.slice(8, 10), bytes.slice(10)]
    .map(part => part.toString('hex')).join('-');
};
