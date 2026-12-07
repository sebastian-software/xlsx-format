/**
 * Pre-computed slicing-by-8 CRC32 lookup tables using the standard polynomial
 * 0xEDB88320 (ISO 3309 / ITU-T V.42, bit-reversed form of 0x04C11DB7).
 *
 * Processing 8 bytes per loop iteration eliminates the per-byte serial
 * dependency chain of a single-table loop while staying pure JS and
 * zero-dependency across Node.js and browsers.
 */
const T0 = new Uint32Array(256);
const T1 = new Uint32Array(256);
const T2 = new Uint32Array(256);
const T3 = new Uint32Array(256);
const T4 = new Uint32Array(256);
const T5 = new Uint32Array(256);
const T6 = new Uint32Array(256);
const T7 = new Uint32Array(256);

for (let i = 0; i < 256; i++) {
	let c = i;
	for (let j = 0; j < 8; j++) {
		// If LSB is set, shift right and XOR with polynomial; otherwise just shift
		c = c & 1 ? (c >>> 1) ^ 0xedb88320 : c >>> 1;
	}
	T0[i] = c;
}
for (let i = 0; i < 256; i++) {
	const t1 = (T0[i] >>> 8) ^ T0[T0[i] & 0xff];
	const t2 = (t1 >>> 8) ^ T0[t1 & 0xff];
	const t3 = (t2 >>> 8) ^ T0[t2 & 0xff];
	const t4 = (t3 >>> 8) ^ T0[t3 & 0xff];
	const t5 = (t4 >>> 8) ^ T0[t4 & 0xff];
	const t6 = (t5 >>> 8) ^ T0[t5 & 0xff];
	const t7 = (t6 >>> 8) ^ T0[t6 & 0xff];
	T1[i] = t1;
	T2[i] = t2;
	T3[i] = t3;
	T4[i] = t4;
	T5[i] = t5;
	T6[i] = t6;
	T7[i] = t7;
}

/**
 * Compute the CRC32 checksum of a byte buffer.
 *
 * Uses slicing-by-8 table-driven CRC32: start with all bits set (0xFFFFFFFF),
 * fold 8 bytes per iteration through T0..T7, handle the tail byte-by-byte,
 * and invert at the end.
 *
 * @param buf - Input bytes
 * @returns Unsigned 32-bit CRC32 value
 */
export function crc32(buf: Uint8Array): number {
	let crc = 0xffffffff;
	let i = 0;
	const len = buf.length;
	const limit = len - 7;
	while (i < limit) {
		const lo = crc ^ (buf[i] | (buf[i + 1] << 8) | (buf[i + 2] << 16) | (buf[i + 3] << 24));
		crc =
			T7[lo & 0xff] ^
			T6[(lo >>> 8) & 0xff] ^
			T5[(lo >>> 16) & 0xff] ^
			T4[lo >>> 24] ^
			T3[buf[i + 4]] ^
			T2[buf[i + 5]] ^
			T1[buf[i + 6]] ^
			T0[buf[i + 7]];
		i += 8;
	}
	for (; i < len; i++) {
		crc = (crc >>> 8) ^ T0[(crc ^ buf[i]) & 0xff];
	}
	// Final inversion; >>> 0 ensures unsigned 32-bit result
	return (crc ^ 0xffffffff) >>> 0;
}
