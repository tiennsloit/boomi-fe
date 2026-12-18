"use strict";
// Minimal ZIP reader for the zips made by zip.js (stored or deflate, no zip64).

const zlib = require("node:zlib");
const { crc32 } = require("./zip");

// Returns [{ name, data }]. Throws on anything it does not understand.
function readZip(buffer) {
  let end = -1;
  for (let i = buffer.length - 22; i >= Math.max(0, buffer.length - 22 - 0xffff); i -= 1) {
    if (buffer.readUInt32LE(i) === 0x06054b50) {
      end = i;
      break;
    }
  }
  if (end < 0) {
    throw new Error("Not a zip file.");
  }
  const count = buffer.readUInt16LE(end + 10);
  let pos = buffer.readUInt32LE(end + 16);
  const entries = [];
  for (let n = 0; n < count; n += 1) {
    if (buffer.readUInt32LE(pos) !== 0x02014b50) {
      throw new Error("The zip directory is damaged.");
    }
    const method = buffer.readUInt16LE(pos + 10);
    const crc = buffer.readUInt32LE(pos + 16);
    const packedSize = buffer.readUInt32LE(pos + 20);
    const nameLength = buffer.readUInt16LE(pos + 28);
    const extraLength = buffer.readUInt16LE(pos + 30);
    const commentLength = buffer.readUInt16LE(pos + 32);
    const localOffset = buffer.readUInt32LE(pos + 42);
    const name = buffer.toString("utf8", pos + 46, pos + 46 + nameLength);
    pos += 46 + nameLength + extraLength + commentLength;

    const localName = buffer.readUInt16LE(localOffset + 26);
    const localExtra = buffer.readUInt16LE(localOffset + 28);
    const start = localOffset + 30 + localName + localExtra;
    const packed = buffer.subarray(start, start + packedSize);
    if (name.endsWith("/")) {
      continue;
    }
    let data;
    if (method === 0) {
      data = Buffer.from(packed);
    } else if (method === 8) {
      data = zlib.inflateRawSync(packed);
    } else {
      throw new Error(`Unsupported compression in ${name}.`);
    }
    if (crc32(data) !== crc) {
      throw new Error(`Damaged file in zip: ${name}`);
    }
    entries.push({ name, data });
  }
  return entries;
}

module.exports = { readZip };
