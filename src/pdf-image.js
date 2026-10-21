// Raster image decoding for the PDF writer (docs/SPEC.md §8).
//
// PNG and JPEG go in without being re-encoded: PNG keeps its compressed IDAT
// stream and the PDF reader applies the same predictor (PNG filtering), and JPEG
// is embedded as DCTDecode bytes as-is. Only an alpha channel forces a decode,
// because PDF wants it as a separate soft mask. Everything else is reported, not
// guessed: a GIF or a WebP is `null` and the caller draws the alt text.

const PNG_SIG = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];

const u32 = (b, i) => ((b[i] << 24) | (b[i + 1] << 16) | (b[i + 2] << 8) | b[i + 3]) >>> 0;

/** Inflate a PNG's IDAT with a ceiling: a 4-byte stream can declare 20 000². */
async function zlib(data, limit) {
  const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate'));
  const reader = stream.getReader();
  const chunks = [];
  let total = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    total += value.length;
    if (total > limit) { await reader.cancel(); throw new Error('over the image size limit'); }
    chunks.push(value);
  }
  const out = new Uint8Array(total);
  let at = 0;
  for (const c of chunks) { out.set(c, at); at += c.length; }
  return out;
}

/** Pixel ceilings, applied before any allocation the header asks for. */
const MAX_PIXELS = 40_000_000;
const MAX_SIDE = 20_000;

const dimsOk = (w, h) => w > 0 && h > 0 && w <= MAX_SIDE && h <= MAX_SIDE && w * h <= MAX_PIXELS;

function deflate(data) {
  return new Promise((resolve, reject) => {
    const stream = new Blob([data]).stream().pipeThrough(new CompressionStream('deflate'));
    new Response(stream).arrayBuffer().then((b) => resolve(new Uint8Array(b)), reject);
  });
}

/** Undo PNG's per-scanline filters (0 none, 1 sub, 2 up, 3 average, 4 paeth). */
function unfilter(raw, width, height, bpp) {
  const stride = width * bpp;
  const out = new Uint8Array(stride * height);
  let src = 0;

  for (let y = 0; y < height; y++) {
    const filter = raw[src++];
    const row = y * stride;
    const prev = row - stride;

    for (let x = 0; x < stride; x++) {
      const value = raw[src++];
      const a = x >= bpp ? out[row + x - bpp] : 0;
      const b = y > 0 ? out[prev + x] : 0;
      const c = x >= bpp && y > 0 ? out[prev + x - bpp] : 0;

      if (filter === 0) out[row + x] = value;
      else if (filter === 1) out[row + x] = value + a;
      else if (filter === 2) out[row + x] = value + b;
      else if (filter === 3) out[row + x] = value + ((a + b) >> 1);
      else if (filter === 4) {
        const p = a + b - c;
        const pa = Math.abs(p - a);
        const pb = Math.abs(p - b);
        const pc = Math.abs(p - c);
        out[row + x] = value + (pa <= pb && pa <= pc ? a : pb <= pc ? b : c);
      } else out[row + x] = value;
    }
  }

  return out;
}

const hex = (bytes) => [...bytes].map((b) => b.toString(16).padStart(2, '0')).join('');

/** PNG chunk walk: IHDR geometry, PLTE palette, IDAT payload, tRNS alpha. */
function pngChunks(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const chunks = { idat: [], palette: null, trns: null };
  let at = 8;

  while (at + 8 <= bytes.length) {
    const len = view.getUint32(at);
    const type = String.fromCharCode(bytes[at + 4], bytes[at + 5], bytes[at + 6], bytes[at + 7]);
    const body = bytes.subarray(at + 8, at + 8 + len);

    if (type === 'IHDR') {
      chunks.width = view.getUint32(at + 8);
      chunks.height = view.getUint32(at + 12);
      chunks.depth = bytes[at + 16];
      chunks.color = bytes[at + 17];
      chunks.interlace = bytes[at + 20];
    } else if (type === 'PLTE') chunks.palette = body;
    else if (type === 'tRNS') chunks.trns = body;
    else if (type === 'IDAT') chunks.idat.push(body);
    else if (type === 'IEND') break;

    at += 12 + len;
  }

  return chunks;
}

function concat(parts) {
  const total = parts.reduce((n, p) => n + p.length, 0);
  const out = new Uint8Array(total);
  let at = 0;
  for (const p of parts) { out.set(p, at); at += p.length; }
  return out;
}

/**
 * A PNG as PDF image data. Non-alpha files keep their compressed stream (the
 * writer sets Predictor 15); alpha is decoded, split, and re-deflated — once,
 * at export time, never per keystroke.
 */
async function decodePng(bytes, warn) {
  const c = pngChunks(bytes);

  if (!c.width || !c.height) { warn('a PNG with no IHDR is skipped'); return null; }
  if (!dimsOk(c.width, c.height)) { warn(`a PNG declaring ${c.width}x${c.height} pixels is skipped`); return null; }
  if (c.interlace) { warn('an interlaced PNG is skipped (re-save it without interlacing)'); return null; }
  if (c.color === 1 || c.color === 5) { warn('a PNG with an unknown color type is skipped'); return null; }
  if (c.depth === 16) { warn('a 16-bit PNG is skipped'); return null; }
  if (c.color === 3 && !c.palette) { warn('a palette PNG with no PLTE is skipped'); return null; }

  const colors = c.color === 0 || c.color === 4 ? 1 : c.color === 3 ? 1 : 3;
  const colorSpace = c.color === 3
    ? `[/Indexed /DeviceRGB ${c.palette.length / 3 - 1} <${hex(c.palette)}>]`
    : colors === 1 ? '/DeviceGray' : '/DeviceRGB';
  const bpc = c.color === 3 ? c.depth : c.depth;
  const params = `<< /Predictor 15 /Colors ${colors} /BitsPerComponent ${bpc} /Columns ${c.width} >>`;
  const image = { width: c.width, height: c.height, colorSpace, bpc, params, alpha: null };

  if (c.color !== 4 && c.color !== 6) {
    image.stream = concat(c.idat);
    if (c.trns) warn('a PNG with a color-key transparency (tRNS) is drawn opaque');
    return image;
  }

  // Alpha: decode, unfilter, then keep the color planes and the alpha plane apart.
  const bpp = c.color === 6 ? 4 : 2;
  const expected = (c.width * bpp + 1) * c.height;
  if (expected > MAX_PIXELS * 4 + c.height) { warn('a PNG whose unfiltered image would be too large is skipped'); return null; }
  let raw;
  try { raw = await zlib(concat(c.idat), expected); }
  catch { warn('a PNG whose compressed data does not decode is skipped'); return null; }
  if (raw.length !== expected) { warn('a PNG with a truncated image is skipped'); return null; }
  raw = unfilter(raw, c.width, c.height, bpp);
  const color = new Uint8Array(c.width * c.height * (bpp - 1));
  const alpha = new Uint8Array(c.width * c.height);

  for (let i = 0, o = 0; i < raw.length; i += bpp, o++) {
    color.set(raw.subarray(i, i + bpp - 1), o * (bpp - 1));
    alpha[o] = raw[i + bpp - 1];
  }

  image.stream = await deflate(color);
  image.params = `<< /Colors ${bpp - 1} /BitsPerComponent 8 /Columns ${c.width} >>`;
  image.colorSpace = bpp === 4 ? '/DeviceRGB' : '/DeviceGray';
  image.alpha = await deflate(alpha);
  return image;
}

/** JPEG dimensions and component count from the SOF marker. */
function jpegInfo(bytes) {
  let at = 2;

  while (at + 9 < bytes.length) {
    if (bytes[at] !== 0xff) { at += 1; continue; }
    const marker = bytes[at + 1];
    if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) { at += 2; continue; }
    const len = (bytes[at + 2] << 8) | bytes[at + 3];
    if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
      return {
        height: (bytes[at + 5] << 8) | bytes[at + 6],
        width: (bytes[at + 7] << 8) | bytes[at + 8],
        components: bytes[at + 9],
      };
    }
    at += 2 + len;
  }

  return null;
}

/**
 * `{width, height, stream, colorSpace, bpc, params, alpha}` for an embeddable
 * raster, or `null` (with a warning) for anything the PDF writer cannot show.
 */
export async function decodeImage(bytes, mime, warn) {
  if (!bytes || !bytes.length) return null;
  const isPng = PNG_SIG.every((b, i) => bytes[i] === b);
  const isJpeg = bytes[0] === 0xff && bytes[1] === 0xd8;

  if (isPng) {
    try { return await decodePng(bytes, warn); }
    catch { warn('a PNG that does not decode is skipped'); return null; }
  }

  if (isJpeg) {
    const info = jpegInfo(bytes);
    if (!info) { warn('a JPEG with no SOF marker is skipped'); return null; }
    if (!dimsOk(info.width, info.height)) { warn(`a JPEG declaring ${info.width}x${info.height} pixels is skipped`); return null; }
    if (info.components === 4) { warn('a CMYK JPEG is skipped'); return null; }
    return {
      width: info.width,
      height: info.height,
      stream: bytes,
      colorSpace: info.components === 1 ? '/DeviceGray' : '/DeviceRGB',
      bpc: 8,
      params: null,
      alpha: null,
      dct: true,
    };
  }

  const kind = String.fromCharCode(...bytes.subarray(0, 4));
  if (kind.startsWith('GIF') || kind === 'RIFF') warn('a GIF/WebP image is not embeddable in a PDF; its alt text is drawn');
  else if (/^<\\?xml|^<svg/i.test(new TextDecoder().decode(bytes.subarray(0, 8)))) warn('an SVG image is not embeddable in a PDF; its alt text is drawn');
  return null;
}
