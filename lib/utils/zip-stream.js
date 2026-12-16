const {Zip, ZipDeflate, ZipPassThrough, Unzip, UnzipInflate} = require('fflate');
const {Writable} = require('readable-stream');
const {stringToBuffer} = require('./browser-buffer-encode');

// Feed the inflater only when the consumer asks for more data. One compressed
// chunk may end an entry and contain the start of several more.
async function* readZip(source) {
  const entries = [];
  const zip = new Unzip(file => {
    const entry = {path: file.name.replace(/^\//, ''), chunks: [], done: false};
    entries.push(entry);
    file.ondata = (error, data, final) => {
      if (error) throw error;
      if (data.length) entry.chunks.push(Buffer.from(data.buffer, data.byteOffset, data.length));
      entry.done = final;
    };
    file.start();
  });
  zip.register(UnzipInflate);

  async function* inflate() {
    const maxFooter = 22 + 0xffff;
    let chunks = [];
    let length = 0;
    for await (const chunk of source) {
      for (let i = 0; i < chunk.length; i += 4096) {
        zip.push(chunk.subarray(i, i + 4096));
        yield;
      }
      // Unzip reads local headers only. Keep enough bytes to check for the
      // end-of-central-directory record, including the optional ZIP comment.
      const piece = chunk.subarray(-maxFooter);
      chunks.push(piece);
      length += piece.length;
      if (length > 2 * maxFooter) {
        chunks = [Buffer.concat(chunks).subarray(-maxFooter)];
        length = maxFooter;
      }
    }
    zip.push(new Uint8Array(0), true);
    const tail = Buffer.concat(chunks).subarray(-maxFooter);
    const end = tail.lastIndexOf('PK\x05\x06', tail.length - 22);
    if (end < 0 || end + 22 > tail.length || end + 22 + tail.readUInt16LE(end + 20) > tail.length) {
      throw new Error('Invalid or truncated ZIP file');
    }
  }

  const input = inflate();
  async function* contents(entry) {
    while (true) {
      yield* entry.chunks;
      entry.chunks.length = 0;
      if (entry.done) return;
      if ((await input.next()).done) throw new Error('Incomplete ZIP entry');
    }
  }

  try {
    while (entries.length || !(await input.next()).done) {
      if (entries.length) {
        const entry = entries.shift();
        yield {path: entry.path, data: contents(entry)};
        // A parser can stop at the closing XML tag or ignore the entry entirely.
        while (!entry.done) {
          entry.chunks.length = 0;
          if ((await input.next()).done) throw new Error('Incomplete ZIP entry');
        }
      }
    }
  } finally {
    await input.return();
  }
}

// fflate automatically emits ZIP64 for large archives. The streaming API
// also allows callers to request it for small archives and set a ZIP comment.
function finishDirectory(directory, {forceZip64, comment}) {
  // Streamed fflate entries always use data descriptors, but fflate sets that
  // flag only in local headers. LibreOffice rejects the mismatch.
  for (let at = 0; directory.readUInt32LE(at) === 0x02014b50;) {
    directory.writeUInt16LE(directory.readUInt16LE(at + 8) | 8, at + 8);
    at += 46 + directory.readUInt16LE(at + 28) + directory.readUInt16LE(at + 30) + directory.readUInt16LE(at + 32);
  }
  const end = directory.subarray(-22);
  if (forceZip64 && end.readUInt32LE(16) !== 0xffffffff) {
    const count = end.readUInt16LE(10);
    const size = end.readUInt32LE(12);
    const offset = end.readUInt32LE(16);
    const zip64 = Buffer.alloc(76); // 56-byte end record + 20-byte locator
    zip64.writeUInt32LE(0x06064b50, 0);
    zip64.writeUInt32LE(44, 4);
    zip64.writeUInt16LE(45, 12);
    zip64.writeUInt16LE(45, 14);
    zip64.writeUInt32LE(count, 24);
    zip64.writeUInt32LE(count, 32);
    zip64.writeUInt32LE(size, 40);
    zip64.writeUInt32LE(offset, 48);
    zip64.writeUInt32LE(0x07064b50, 56);
    zip64.writeUIntLE(offset + size, 64, 6);
    zip64.writeUInt32LE(1, 72);
    end.fill(0xff, 8, 20);
    directory = Buffer.concat([directory.subarray(0, -22), zip64, end]);
  }
  if (comment) {
    const bytes = Buffer.from(comment);
    directory.writeUInt16LE(bytes.length, directory.length - 2);
    directory = Buffer.concat([directory, bytes]);
  }
  return directory;
}

class ZipWriter {
  constructor(stream, options = {}, createDeflate) {
    if (options.comment && Buffer.byteLength(options.comment) > 0xffff) {
      throw new Error('ZIP comment exceeds 65535 bytes');
    }
    if (options.compression && !['STORE', 'DEFLATE'].includes(options.compression.toUpperCase())) {
      throw new Error(`${options.compression} is not a valid compression method`);
    }
    this.options = options;
    this.createDeflate = createDeflate;
    this.finished = new Promise((resolve, reject) => {
      this.reject = reject;
      stream.once('finish', resolve);
      stream.once('error', reject);
      this.zip = new Zip((error, chunk, final) => {
        if (error) {
          reject(error);
          return;
        }
        const buffer = Buffer.from(chunk.buffer, chunk.byteOffset, chunk.length);
        stream.write(final ? finishDirectory(buffer, options) : buffer);
        if (final) stream.end();
      });
    });
    // Output can fail while the caller is still adding rows, before commit().
    this.finished.catch(() => {});
  }

  append(data, {name, base64}) {
    const {compression, compressionOptions, store, zlib} = this.options;
    const {level} = compressionOptions || zlib || {};
    const path = name.replace(/^\//, '');
    let file;
    if (store || compression?.toUpperCase() === 'STORE' || level === 0) {
      file = new ZipPassThrough(path);
    } else if (zlib && this.createDeflate) {
      file = this.createDeflate(path, zlib);
    } else {
      file = new ZipDeflate(path, {level: level === -1 || level === undefined ? 6 : level});
    }
    const now = new Date();
    if (!this.options.forceLocalTime) file.mtime = now.getTime() + (now.getTimezoneOffset() * 60000);
    this.zip.add(file);
    if (data.pipe) {
      data.once('error', this.reject);
      data.pipe(new Writable({
        write(chunk, encoding, callback) {
          file.push(chunk);
          callback();
        },
        final(callback) {
          file.push(new Uint8Array(0), true);
          callback();
        },
      }));
    } else {
      const bytes = base64 ? Buffer.from(data, 'base64') : stringToBuffer(data);
      file.push(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes), true);
    }
  }

  finalize() {
    this.zip.end();
    return this.finished;
  }
}

module.exports = {ZipWriter, readZip};
