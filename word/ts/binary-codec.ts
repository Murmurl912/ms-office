/**
 * Word Web C++ Wasm 引擎（`line-core.wasm` + `page-core.wasm`，ABI `0x485099fc`）的小端二进制序列化编解码器。
 *
 * 严格对应原版混淆模块中的 `cN(u8) / dN(u16) / eN(i32) / fN(u32) / n6b(utf16)` 写出原语
 * 以及 `gN(u8) / hN(u16) / vl(i32) / jN(u32) / f32 / utf16` 读取原语。
 */

import { createHash } from 'node:crypto';
import fs from 'node:fs';

export const EXPECTED_ASSET_SHA256: Readonly<Record<string, string>> = {
  'line-core.wasm': 'd16ce6ac2bcc6098a04b1b1afb2df751c1cb66a4ef924e10475ef119acac3820',
  'page-core.wasm': '55183e6d878e64b57099e3c99d877bb5cd49903a6d1951bd2c8164efaca574ee',
};

export function sha256Hex(buf: Uint8Array): string {
  return createHash('sha256').update(buf).digest('hex');
}

export function loadVerifiedWasmAsset(assetsDir: string, fileName: keyof typeof EXPECTED_ASSET_SHA256): Buffer {
  const fullPath = `${assetsDir}/${fileName}`;
  if (!fs.existsSync(fullPath)) {
    throw new Error(`未找到 Word Web 原生 Wasm 资产: ${fullPath}`);
  }
  const bytes = fs.readFileSync(fullPath);
  const expected = EXPECTED_ASSET_SHA256[fileName];
  if (expected) {
    const actual = sha256Hex(bytes);
    if (actual !== expected) {
      throw new Error(`${fileName} SHA-256 校验失败: 期望 ${expected}, 实际 ${actual}`);
    }
  }
  return bytes;
}

export class BinaryWriter {
  private buf: ArrayBuffer;
  private view: DataView;
  private pos: number;

  constructor(initialSize = 1024) {
    this.buf = new ArrayBuffer(initialSize);
    this.view = new DataView(this.buf);
    this.pos = 0;
  }

  private ensure(extraBytes: number): void {
    const needed = this.pos + extraBytes;
    if (needed <= this.buf.byteLength) return;
    let next = Math.max(64, this.buf.byteLength * 2);
    while (next < needed) next *= 2;
    const grown = new ArrayBuffer(next);
    new Uint8Array(grown).set(new Uint8Array(this.buf, 0, this.pos));
    this.buf = grown;
    this.view = new DataView(this.buf);
  }

  get byteLength(): number {
    return this.pos;
  }

  u8(value: number): void {
    this.ensure(1);
    this.view.setUint8(this.pos, value & 0xff);
    this.pos += 1;
  }

  bool(value: boolean): void {
    this.u8(value ? 1 : 0);
  }

  u16(value: number): void {
    this.ensure(2);
    this.view.setUint16(this.pos, value & 0xffff, true);
    this.pos += 2;
  }

  i32(value: number): void {
    this.ensure(4);
    this.view.setInt32(this.pos, value | 0, true);
    this.pos += 4;
  }

  u32(value: number): void {
    this.ensure(4);
    this.view.setUint32(this.pos, value >>> 0, true);
    this.pos += 4;
  }

  f32(value: number): void {
    this.ensure(4);
    this.view.setFloat32(this.pos, value, true);
    this.pos += 4;
  }

  utf16(str: string): void {
    const s = String(str ?? '');
    this.ensure(4 + s.length * 2);
    this.view.setUint32(this.pos, s.length >>> 0, true);
    this.pos += 4;
    for (let i = 0; i < s.length; i++) {
      this.view.setUint16(this.pos, s.charCodeAt(i), true);
      this.pos += 2;
    }
  }

  bytes(): Uint8Array {
    return new Uint8Array(this.buf, 0, this.pos);
  }
}

export class BinaryReader {
  private readonly view: DataView;
  private pos: number;

  constructor(buffer: ArrayBufferLike, byteOffset = 0) {
    this.view = new DataView(buffer);
    this.pos = byteOffset;
  }

  get offset(): number {
    return this.pos;
  }

  u8(): number {
    const v = this.view.getUint8(this.pos);
    this.pos += 1;
    return v;
  }

  bool(): boolean {
    return this.u8() !== 0;
  }

  u16(): number {
    const v = this.view.getUint16(this.pos, true);
    this.pos += 2;
    return v;
  }

  i32(): number {
    const v = this.view.getInt32(this.pos, true);
    this.pos += 4;
    return v;
  }

  u32(): number {
    const v = this.view.getUint32(this.pos, true);
    this.pos += 4;
    return v;
  }

  f32(): number {
    const v = this.view.getFloat32(this.pos, true);
    this.pos += 4;
    return v;
  }

  utf16(): string {
    const len = this.u32();
    const slice = new Uint8Array(this.view.buffer, this.pos, len * 2);
    this.pos += len * 2;
    return Buffer.from(slice.buffer, slice.byteOffset, slice.byteLength).toString('utf16le');
  }
}

export function serializeWith<T>(value: T, encoder: (val: T, writer: BinaryWriter) => void, initialSize = 256): Uint8Array {
  const writer = new BinaryWriter(initialSize);
  encoder(value, writer);
  return writer.bytes();
}

export function deserializeWith<T>(buffer: ArrayBufferLike, byteOffset: number, decoder: (reader: BinaryReader) => T): T {
  return decoder(new BinaryReader(buffer, byteOffset));
}
