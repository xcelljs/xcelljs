/**
 * SHA-512 (FIPS 180-4), synchronous and dependency-free, for Excel's
 * password hashes (Web Crypto's digest is asynchronous, and a password hash
 * runs it 100,000 times). 64-bit words are kept as high and low 32-bit
 * halves.
 */

// prettier-ignore
const K = new Uint32Array([
  0x428a2f98, 0xd728ae22, 0x71374491, 0x23ef65cd, 0xb5c0fbcf, 0xec4d3b2f, 0xe9b5dba5, 0x8189dbbc,
  0x3956c25b, 0xf348b538, 0x59f111f1, 0xb605d019, 0x923f82a4, 0xaf194f9b, 0xab1c5ed5, 0xda6d8118,
  0xd807aa98, 0xa3030242, 0x12835b01, 0x45706fbe, 0x243185be, 0x4ee4b28c, 0x550c7dc3, 0xd5ffb4e2,
  0x72be5d74, 0xf27b896f, 0x80deb1fe, 0x3b1696b1, 0x9bdc06a7, 0x25c71235, 0xc19bf174, 0xcf692694,
  0xe49b69c1, 0x9ef14ad2, 0xefbe4786, 0x384f25e3, 0x0fc19dc6, 0x8b8cd5b5, 0x240ca1cc, 0x77ac9c65,
  0x2de92c6f, 0x592b0275, 0x4a7484aa, 0x6ea6e483, 0x5cb0a9dc, 0xbd41fbd4, 0x76f988da, 0x831153b5,
  0x983e5152, 0xee66dfab, 0xa831c66d, 0x2db43210, 0xb00327c8, 0x98fb213f, 0xbf597fc7, 0xbeef0ee4,
  0xc6e00bf3, 0x3da88fc2, 0xd5a79147, 0x930aa725, 0x06ca6351, 0xe003826f, 0x14292967, 0x0a0e6e70,
  0x27b70a85, 0x46d22ffc, 0x2e1b2138, 0x5c26c926, 0x4d2c6dfc, 0x5ac42aed, 0x53380d13, 0x9d95b3df,
  0x650a7354, 0x8baf63de, 0x766a0abb, 0x3c77b2a8, 0x81c2c92e, 0x47edaee6, 0x92722c85, 0x1482353b,
  0xa2bfe8a1, 0x4cf10364, 0xa81a664b, 0xbc423001, 0xc24b8b70, 0xd0f89791, 0xc76c51a3, 0x0654be30,
  0xd192e819, 0xd6ef5218, 0xd6990624, 0x5565a910, 0xf40e3585, 0x5771202a, 0x106aa070, 0x32bbd1b8,
  0x19a4c116, 0xb8d2d0c8, 0x1e376c08, 0x5141ab53, 0x2748774c, 0xdf8eeb99, 0x34b0bcb5, 0xe19b48a8,
  0x391c0cb3, 0xc5c95a63, 0x4ed8aa4a, 0xe3418acb, 0x5b9cca4f, 0x7763e373, 0x682e6ff3, 0xd6b2b8a3,
  0x748f82ee, 0x5defb2fc, 0x78a5636f, 0x43172f60, 0x84c87814, 0xa1f0ab72, 0x8cc70208, 0x1a6439ec,
  0x90befffa, 0x23631e28, 0xa4506ceb, 0xde82bde9, 0xbef9a3f7, 0xb2c67915, 0xc67178f2, 0xe372532b,
  0xca273ece, 0xea26619c, 0xd186b8c7, 0x21c0c207, 0xeada7dd6, 0xcde0eb1e, 0xf57d4f7f, 0xee6ed178,
  0x06f067aa, 0x72176fba, 0x0a637dc5, 0xa2c898a6, 0x113f9804, 0xbef90dae, 0x1b710b35, 0x131c471b,
  0x28db77f5, 0x23047d84, 0x32caab7b, 0x40c72493, 0x3c9ebe0a, 0x15c9bebc, 0x431d67c4, 0x9c100d4c,
  0x4cc5d4be, 0xcb3e42b6, 0x597f299c, 0xfc657e2a, 0x5fcb6fab, 0x3ad6faec, 0x6c44198c, 0x4a475817,
]);

// prettier-ignore
const INITIAL = [
  0x6a09e667, 0xf3bcc908, 0xbb67ae85, 0x84caa73b, 0x3c6ef372, 0xfe94f82b, 0xa54ff53a, 0x5f1d36f1,
  0x510e527f, 0xade682d1, 0x9b05688c, 0x2b3e6c1f, 0x1f83d9ab, 0xfb41bd6b, 0x5be0cd19, 0x137e2179,
];

/** Scratch message schedule, high/low halves interleaved. */
const W = new Uint32Array(160);

export function sha512(data: Uint8Array): Uint8Array {
  // Padding: 0x80, zeros, then the bit length as a 128-bit big-endian number.
  const blocks = Math.ceil((data.length + 17) / 128);
  const padded = new Uint8Array(blocks * 128);
  padded.set(data);
  padded[data.length] = 0x80;
  const bits = data.length * 8;
  const view = new DataView(padded.buffer);
  view.setUint32(padded.length - 8, Math.floor(bits / 0x1_0000_0000));
  view.setUint32(padded.length - 4, bits >>> 0);

  const h = new Uint32Array(INITIAL);
  for (let offset = 0; offset < padded.length; offset += 128)
    compress(h, view, offset);
  const out = new Uint8Array(64);
  const outView = new DataView(out.buffer);
  for (let i = 0; i < 16; i++) outView.setUint32(i * 4, h[i]!);
  return out;
}

function compress(h: Uint32Array, view: DataView, offset: number): void {
  for (let i = 0; i < 32; i++) W[i] = view.getUint32(offset + i * 4);
  for (let i = 32; i < 160; i += 2) {
    // σ0(w[t-15]) and σ1(w[t-2])
    let xh = W[i - 30]!;
    let xl = W[i - 29]!;
    const s0h = rotrH(xh, xl, 1) ^ rotrH(xh, xl, 8) ^ (xh >>> 7);
    const s0l = rotrL(xh, xl, 1) ^ rotrL(xh, xl, 8) ^ ((xl >>> 7) | (xh << 25));
    xh = W[i - 4]!;
    xl = W[i - 3]!;
    const s1h = rotrH(xh, xl, 19) ^ rotrH(xl, xh, 29) ^ (xh >>> 6);
    const s1l =
      rotrL(xh, xl, 19) ^ rotrL(xl, xh, 29) ^ ((xl >>> 6) | (xh << 26));
    const lo = (s0l >>> 0) + (s1l >>> 0) + W[i - 13]! + W[i - 31]!;
    const hi =
      s0h + s1h + W[i - 14]! + W[i - 32]! + Math.floor(lo / 0x1_0000_0000);
    W[i] = hi;
    W[i + 1] = lo;
  }
  let ah = h[0]!,
    al = h[1]!,
    bh = h[2]!,
    bl = h[3]!;
  let ch = h[4]!,
    cl = h[5]!,
    dh = h[6]!,
    dl = h[7]!;
  let eh = h[8]!,
    el = h[9]!,
    fh = h[10]!,
    fl = h[11]!;
  let gh = h[12]!,
    gl = h[13]!,
    hh = h[14]!,
    hl = h[15]!;
  for (let i = 0; i < 160; i += 2) {
    // Σ1(e), Ch(e, f, g), Σ0(a), Maj(a, b, c)
    const S1h = rotrH(eh, el, 14) ^ rotrH(eh, el, 18) ^ rotrH(el, eh, 9);
    const S1l = rotrL(eh, el, 14) ^ rotrL(eh, el, 18) ^ rotrL(el, eh, 9);
    const chh = (eh & fh) ^ (~eh & gh);
    const chl = (el & fl) ^ (~el & gl);
    const S0h = rotrH(ah, al, 28) ^ rotrH(al, ah, 2) ^ rotrH(al, ah, 7);
    const S0l = rotrL(ah, al, 28) ^ rotrL(al, ah, 2) ^ rotrL(al, ah, 7);
    const majh = (ah & bh) ^ (ah & ch) ^ (bh & ch);
    const majl = (al & bl) ^ (al & cl) ^ (bl & cl);
    // t1 = h + Σ1 + Ch + K[i] + W[i]; t2 = Σ0 + Maj
    const t1l = hl + (S1l >>> 0) + (chl >>> 0) + K[i + 1]! + W[i + 1]!;
    const t1h =
      hh + S1h + chh + K[i]! + W[i]! + Math.floor(t1l / 0x1_0000_0000);
    const t2l = (S0l >>> 0) + (majl >>> 0);
    const t2h = S0h + majh + Math.floor(t2l / 0x1_0000_0000);
    hh = gh;
    hl = gl;
    gh = fh;
    gl = fl;
    fh = eh;
    fl = el;
    let sum = dl + (t1l >>> 0);
    eh = (dh + t1h + Math.floor(sum / 0x1_0000_0000)) >>> 0;
    el = sum >>> 0;
    dh = ch;
    dl = cl;
    ch = bh;
    cl = bl;
    bh = ah;
    bl = al;
    sum = (t1l >>> 0) + (t2l >>> 0);
    ah = (t1h + t2h + Math.floor(sum / 0x1_0000_0000)) >>> 0;
    al = sum >>> 0;
  }
  add(h, 0, ah, al);
  add(h, 2, bh, bl);
  add(h, 4, ch, cl);
  add(h, 6, dh, dl);
  add(h, 8, eh, el);
  add(h, 10, fh, fl);
  add(h, 12, gh, gl);
  add(h, 14, hh, hl);
}

/** High half of a 64-bit rotate right by `n` (1–31); swap halves for 32–63. */
function rotrH(h: number, l: number, n: number): number {
  return (h >>> n) | (l << (32 - n));
}

function rotrL(h: number, l: number, n: number): number {
  return (l >>> n) | (h << (32 - n));
}

function add(h: Uint32Array, i: number, hi: number, lo: number): void {
  const sum = h[i + 1]! + lo;
  h[i] = h[i]! + hi + Math.floor(sum / 0x1_0000_0000);
  h[i + 1] = sum;
}
