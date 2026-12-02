/**
 * office-crypto.ts — Decrypt password-protected Office files (PPTX, DOCX, XLSX).
 *
 * Implements ECMA-376 Standard & Agile Encryption decryption using Web Crypto API.
 * Custom OLE2/CFB reader (no external dependencies) → reads EncryptionInfo → decrypts → returns ZIP.
 */

// ─── Helpers ──────────────────────────────────────────────

function utf16leEncode(str: string): Uint8Array {
    const buf = new Uint8Array(str.length * 2);
    for (let i = 0; i < str.length; i++) {
        const code = str.charCodeAt(i);
        buf[i * 2] = code & 0xFF;
        buf[i * 2 + 1] = (code >> 8) & 0xFF;
    }
    return buf;
}

function concatBuffers(...buffers: Uint8Array[]): Uint8Array {
    const total = buffers.reduce((s, b) => s + b.length, 0);
    const out = new Uint8Array(total);
    let offset = 0;
    for (const b of buffers) {
        out.set(b, offset);
        offset += b.length;
    }
    return out;
}

function readUint32LE(buf: Uint8Array, offset: number): number {
    return (buf[offset] | (buf[offset + 1] << 8) | (buf[offset + 2] << 16) | (buf[offset + 3] << 24)) >>> 0;
}

function uint32LEBytes(val: number): Uint8Array {
    return new Uint8Array([val & 0xFF, (val >> 8) & 0xFF, (val >> 16) & 0xFF, (val >> 24) & 0xFF]);
}

async function sha1(data: Uint8Array): Promise<Uint8Array> {
    const hash = await crypto.subtle.digest("SHA-1", data as any);
    return new Uint8Array(hash);
}

async function sha256(data: Uint8Array): Promise<Uint8Array> {
    const hash = await crypto.subtle.digest("SHA-256", data as any);
    return new Uint8Array(hash);
}

async function sha512(data: Uint8Array): Promise<Uint8Array> {
    const hash = await crypto.subtle.digest("SHA-512", data as any);
    return new Uint8Array(hash);
}

type HashFn = (data: Uint8Array) => Promise<Uint8Array>;

function getHashFn(name: string): HashFn {
    const n = name.toLowerCase().replace(/[^a-z0-9]/g, "");
    if (n === "sha512") return sha512;
    if (n === "sha256") return sha256;
    return sha1; // default for Standard Encryption
}

function getHashSize(name: string): number {
    const n = name.toLowerCase().replace(/[^a-z0-9]/g, "");
    if (n === "sha512") return 64;
    if (n === "sha256") return 32;
    return 20; // SHA-1
}

async function aesDecryptCBC(key: Uint8Array, iv: Uint8Array, data: Uint8Array): Promise<Uint8Array> {
    const cryptoKey = await crypto.subtle.importKey(
        "raw", key as any, { name: "AES-CBC" }, false, ["decrypt"],
    );
    try {
        const decrypted = await crypto.subtle.decrypt(
            { name: "AES-CBC", iv: iv as any }, cryptoKey, data as any,
        );
        return new Uint8Array(decrypted);
    } catch {
        return aesDecryptCBCNoPad(key, iv, data);
    }
}

async function aesDecryptCBCNoPad(key: Uint8Array, iv: Uint8Array, data: Uint8Array): Promise<Uint8Array> {
    const cryptoKey = await crypto.subtle.importKey(
        "raw", key as any, { name: "AES-CBC" }, false, ["encrypt", "decrypt"],
    );
    
    // We need to append a dummy ciphertext block that decrypts to valid PKCS7 padding ([16, ..., 16]).
    // To do this, we encrypt a plaintext block of sixteens.
    // The IV for this dummy block is the last 16 bytes of the actual ciphertext.
    const lastBlock = data.length >= 16 ? data.slice(-16) : iv;
    const dummyPlain = new Uint8Array(16);
    dummyPlain.fill(16);
    
    const dummyEnc = await crypto.subtle.encrypt({ name: "AES-CBC", iv: lastBlock as any }, cryptoKey, dummyPlain as any);
    const dummyCipher = new Uint8Array(dummyEnc).slice(0, 16);
    
    const paddedCipher = new Uint8Array(data.length + 16);
    paddedCipher.set(data, 0);
    paddedCipher.set(dummyCipher, data.length);
    
    try {
        const decrypted = await crypto.subtle.decrypt(
            { name: "AES-CBC", iv: iv as any }, cryptoKey, paddedCipher as any,
        );
        return new Uint8Array(decrypted).slice(0, data.length);
    } catch (err) {
        throw new Error("AES decryption failed — wrong password?");
    }
}

// ─── Standard Encryption (ECMA-376) ──────────────────────

interface StandardEncInfo {
    type: "standard";
    keyBits: number;
    hashAlgorithm: string;
    saltValue: Uint8Array;
    encryptedVerifier: Uint8Array;
    encryptedVerifierHash: Uint8Array;
}

function parseStandardEncInfo(data: Uint8Array): StandardEncInfo {
    let offset = 8;
    const headerSize = readUint32LE(data, offset);
    offset += 4;

    offset += 4; // flags
    offset += 4; // sizeExtra
    const algID = readUint32LE(data, offset);
    offset += 4;
    offset += 4; // algIDHash

    const keyBits = readUint32LE(data, offset);
    offset += 4;

    offset = 8 + 4 + headerSize;

    const saltSize = readUint32LE(data, offset);
    offset += 4;

    const saltValue = data.slice(offset, offset + saltSize);
    offset += 16;

    const encryptedVerifier = data.slice(offset, offset + 16);
    offset += 16;

    const verifierHashSize = readUint32LE(data, offset);
    offset += 4;

    const encryptedVerifierHash = data.slice(offset, offset + 32);

    return {
        type: "standard",
        keyBits: keyBits || 128,
        hashAlgorithm: "SHA1",
        saltValue,
        encryptedVerifier,
        encryptedVerifierHash,
    };
}

async function deriveStandardKey(password: string, info: StandardEncInfo): Promise<Uint8Array> {
    const hashFn = getHashFn(info.hashAlgorithm);
    const passwordBuf = utf16leEncode(password);

    let h = await hashFn(concatBuffers(info.saltValue, passwordBuf));

    for (let i = 0; i < 50000; i++) {
        h = await hashFn(concatBuffers(uint32LEBytes(i), h));
    }

    const blockKey = new Uint8Array([0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6]);
    const hFinal = await hashFn(concatBuffers(h, blockKey));
    const cbRequiredKeyLength = info.keyBits / 8;
    const cbHash = getHashSize(info.hashAlgorithm);

    const derivedBuf = new Uint8Array(64);
    for (let i = 0; i < derivedBuf.length; i++) {
        derivedBuf[i] = i < cbHash ? (hFinal[i] ^ 0x36) : 0x36;
    }
    const x1 = await hashFn(derivedBuf);
    const derivedBuf2 = new Uint8Array(64);
    for (let i = 0; i < derivedBuf2.length; i++) {
        derivedBuf2[i] = i < cbHash ? (hFinal[i] ^ 0x5C) : 0x5C;
    }
    const x2 = await hashFn(derivedBuf2);
    return concatBuffers(x1, x2).slice(0, cbRequiredKeyLength);
}

async function decryptStandard(password: string, info: StandardEncInfo, encPackage: Uint8Array): Promise<Uint8Array> {
    console.log(`[Pixso IO] Standard: keyBits=${info.keyBits}, hash=${info.hashAlgorithm}, salt=${info.saltValue.length}B`);
    const key = await deriveStandardKey(password, info);
    const iv = new Uint8Array(16);

    const verifier = await aesDecryptCBC(key, iv, info.encryptedVerifier);
    const verifierHash = await aesDecryptCBC(key, iv, info.encryptedVerifierHash);
    const testHash = await sha1(verifier);

    const toHex = (a: Uint8Array, n: number) => Array.from(a.slice(0, n)).map(b => b.toString(16).padStart(2, '0')).join(' ');
    console.log(`[Pixso IO] Std verify: computed=${toHex(testHash, 8)}..., expected=${toHex(verifierHash, 8)}...`);

    if (!testHash.every((b, i) => b === verifierHash[i])) {
        throw new Error("Wrong password");
    }
    console.log(`[Pixso IO] Standard password verified OK!`);

    const decrypted = await aesDecryptCBC(key, iv, encPackage);
    const origSize = readUint32LE(decrypted, 0);

    if (origSize === 0 || origSize > decrypted.length) {
        throw new Error("Decryption produced invalid data — wrong password?");
    }

    return decrypted.slice(8, 8 + origSize);
}

// ─── Agile Encryption (ECMA-376) ─────────────────────────

interface AgileEncInfo {
    type: "agile";
    keyBits: number;
    hashAlgorithm: string;
    saltValue: Uint8Array;
    spinCount: number;
    blockSize: number;
    keyData: {
        saltValue: Uint8Array;
        hashAlgorithm: string;
        keyBits: number;
        blockSize: number;
    };
    encryptedVerifierHashInput: Uint8Array;
    encryptedVerifierHashValue: Uint8Array;
    encryptedKeyValue: Uint8Array;
}

function parseAgileEncInfo(data: Uint8Array): AgileEncInfo {
    // Strip trailing nulls and BOM that might come from OLE2
    let xmlStr = new TextDecoder("utf-8").decode(data.slice(8));
    xmlStr = xmlStr.replace(/\0+$/g, '').replace(/^\uFEFF/, '').trim();

    console.log(`[Pixso IO] EncryptionInfo XML (first 200 chars): ${xmlStr.substring(0, 200)}`);

    const parser = new DOMParser();
    const doc = parser.parseFromString(xmlStr, "application/xml");

    // Check for parse errors
    const parseErr = doc.querySelector("parsererror");
    if (parseErr) {
        console.error("[Pixso IO] XML parse error:", parseErr.textContent);
        throw new Error("Failed to parse EncryptionInfo XML");
    }

    const keyData = doc.querySelector("keyData")!;
    // Try multiple selector strategies for password key encryptor
    let pwNode = doc.querySelector("p\\:encryptedKey")
        || doc.querySelector("encryptedKey")
        || doc.querySelector("passwordKeyEncryptor")
        || doc.querySelector('[uri*="password"] encryptedKey');

    if (!pwNode) throw new Error("Cannot find password encryptor in Agile EncryptionInfo");

    const b64decode = (s: string | null) => s ? Uint8Array.from(atob(s), c => c.charCodeAt(0)) : new Uint8Array(0);

    const result = {
        type: "agile" as const,
        keyBits: parseInt(pwNode.getAttribute("keyBits") || "256"),
        hashAlgorithm: pwNode.getAttribute("hashAlgorithm") || "SHA512",
        saltValue: b64decode(pwNode.getAttribute("saltValue")),
        spinCount: parseInt(pwNode.getAttribute("spinCount") || "100000"),
        blockSize: parseInt(pwNode.getAttribute("blockSize") || "16"),
        keyData: {
            saltValue: b64decode(keyData.getAttribute("saltValue")),
            hashAlgorithm: keyData.getAttribute("hashAlgorithm") || "SHA256",
            keyBits: parseInt(keyData.getAttribute("keyBits") || "256"),
            blockSize: parseInt(keyData.getAttribute("blockSize") || "16"),
        },
        encryptedVerifierHashInput: b64decode(pwNode.getAttribute("encryptedVerifierHashInput")),
        encryptedVerifierHashValue: b64decode(pwNode.getAttribute("encryptedVerifierHashValue")),
        encryptedKeyValue: b64decode(pwNode.getAttribute("encryptedKeyValue")),
    };

    console.log(`[Pixso IO] Agile params: keyBits=${result.keyBits}, hash=${result.hashAlgorithm}, spinCount=${result.spinCount}, blockSize=${result.blockSize}, salt=${result.saltValue.length}B, verifierInput=${result.encryptedVerifierHashInput.length}B, verifierHash=${result.encryptedVerifierHashValue.length}B, keyValue=${result.encryptedKeyValue.length}B`);
    console.log(`[Pixso IO] keyData: keyBits=${result.keyData.keyBits}, hash=${result.keyData.hashAlgorithm}, blockSize=${result.keyData.blockSize}, salt=${result.keyData.saltValue.length}B`);

    return result;
}

async function agileGenerateKey(
    password: string,
    info: AgileEncInfo,
    blockKeyBytes: Uint8Array,
): Promise<Uint8Array> {
    const hashFn = getHashFn(info.hashAlgorithm);
    const passwordBuf = utf16leEncode(password);

    let h = await hashFn(concatBuffers(info.saltValue, passwordBuf));
    for (let i = 0; i < info.spinCount; i++) {
        h = await hashFn(concatBuffers(uint32LEBytes(i), h));
    }

    const hDerived = await hashFn(concatBuffers(h, blockKeyBytes));
    const cbRequiredKeyLength = info.keyBits / 8;
    const cbHash = getHashSize(info.hashAlgorithm);

    if (cbHash >= cbRequiredKeyLength) {
        return hDerived.slice(0, cbRequiredKeyLength);
    }

    const derivedBuf = new Uint8Array(64);
    for (let i = 0; i < derivedBuf.length; i++) {
        derivedBuf[i] = i < cbHash ? (hDerived[i] ^ 0x36) : 0x36;
    }
    const x1 = await hashFn(derivedBuf);
    const derivedBuf2 = new Uint8Array(64);
    for (let i = 0; i < derivedBuf2.length; i++) {
        derivedBuf2[i] = i < cbHash ? (hDerived[i] ^ 0x5C) : 0x5C;
    }
    const x2 = await hashFn(derivedBuf2);
    return concatBuffers(x1, x2).slice(0, cbRequiredKeyLength);
}

async function decryptAgile(password: string, info: AgileEncInfo, encPackage: Uint8Array): Promise<Uint8Array> {
    const hashFn = getHashFn(info.hashAlgorithm);

    const verifierInputKey = await agileGenerateKey(
        password, info,
        new Uint8Array([0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79]),
    );
    const verifierHashKey = await agileGenerateKey(
        password, info,
        new Uint8Array([0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E]),
    );
    const encKeyKey = await agileGenerateKey(
        password, info,
        new Uint8Array([0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6]),
    );

    const iv = info.saltValue.slice(0, info.blockSize);
    const verifierInput = await aesDecryptCBC(verifierInputKey, iv, info.encryptedVerifierHashInput);
    const verifierHash = await aesDecryptCBC(verifierHashKey, iv, info.encryptedVerifierHashValue);

    const computedHash = await hashFn(verifierInput);
    const hashSize = getHashSize(info.hashAlgorithm);

    // Diagnostic: show first bytes for debugging
    const toHex = (arr: Uint8Array, n: number) => Array.from(arr.slice(0, n)).map(b => b.toString(16).padStart(2, '0')).join(' ');
    console.log(`[Pixso IO] Verify: computed=${toHex(computedHash, 8)}..., expected=${toHex(verifierHash, 8)}..., hashSize=${hashSize}`);

    if (!computedHash.slice(0, hashSize).every((b, i) => b === verifierHash[i])) {
        throw new Error("Wrong password");
    }
    console.log(`[Pixso IO] Password verified OK!`);

    const secretKey = await aesDecryptCBC(encKeyKey, iv, info.encryptedKeyValue);
    const decKey = secretKey.slice(0, info.keyData.keyBits / 8);

    const segmentSize = 4096;
    const dataHashFn = getHashFn(info.keyData.hashAlgorithm);
    const totalSize = readUint32LE(encPackage, 0);
    const encData = encPackage.slice(8);

    if (totalSize === 0 || totalSize > encData.length * 2) {
        throw new Error("Decryption produced invalid data — wrong password?");
    }

    const output = new Uint8Array(totalSize);
    let outputOffset = 0;

    const numSegments = Math.ceil(encData.length / segmentSize);
    for (let segIdx = 0; segIdx < numSegments; segIdx++) {
        const start = segIdx * segmentSize;
        const end = Math.min(start + segmentSize, encData.length);
        const segment = encData.slice(start, end);

        const segIvBuf = concatBuffers(info.keyData.saltValue, uint32LEBytes(segIdx));
        const segIvHash = await dataHashFn(segIvBuf);
        const segIv = segIvHash.slice(0, info.keyData.blockSize);

        const decSegment = await aesDecryptCBC(decKey, segIv, segment);

        const bytesToCopy = Math.min(decSegment.length, totalSize - outputOffset);
        if (bytesToCopy > 0) {
            output.set(decSegment.subarray(0, bytesToCopy), outputOffset);
            outputOffset += bytesToCopy;
        }
        if (outputOffset >= totalSize) break;
    }

    return output;
}

// ─── Minimal OLE2/CFB Reader (no dependencies, large file safe) ─

const ENDOFCHAIN = 0xFFFFFFFE;
const FREESECT   = 0xFFFFFFFF;

function readOLE2Streams(buf: ArrayBuffer, streamNames: string[]): Map<string, Uint8Array> {
    const view = new DataView(buf);
    const raw = new Uint8Array(buf);

    // Header
    const sectorSizePow = view.getUint16(30, true);
    const sectorSize = 1 << sectorSizePow;
    const miniSectorSizePow = view.getUint16(32, true);
    const miniSectorSize = 1 << miniSectorSizePow;
    const miniStreamCutoff = view.getUint32(56, true);
    const firstDirSecID = view.getUint32(48, true);
    const firstMiniFATSecID = view.getUint32(60, true);
    const firstDIFATSecID = view.getUint32(68, true) >>> 0;

    // Header DIFAT (109 entries at offset 76)
    const difat: number[] = [];
    for (let i = 0; i < 109; i++) {
        const sid = view.getUint32(76 + i * 4, true) >>> 0;
        if (sid !== FREESECT && sid !== ENDOFCHAIN) {
            difat.push(sid);
        }
    }

    // Extended DIFAT chain
    let difatSec = firstDIFATSecID;
    while (difatSec !== ENDOFCHAIN && difatSec !== FREESECT) {
        const off = (difatSec + 1) * sectorSize;
        const entriesPerSector = (sectorSize / 4) - 1;
        for (let i = 0; i < entriesPerSector; i++) {
            const sid = view.getUint32(off + i * 4, true) >>> 0;
            if (sid !== FREESECT && sid !== ENDOFCHAIN) {
                difat.push(sid);
            }
        }
        difatSec = view.getUint32(off + entriesPerSector * 4, true) >>> 0;
    }

    console.log(`[OLE2] sectorSize=${sectorSize}, difat=${difat.length}, dirSec=${firstDirSecID}`);

    // Build FAT as Uint32Array
    const sectorsPerFAT = sectorSize / 4;
    const fat = new Uint32Array(difat.length * sectorsPerFAT);
    for (let i = 0; i < difat.length; i++) {
        const fatSecOffset = (difat[i] + 1) * sectorSize;
        for (let j = 0; j < sectorsPerFAT; j++) {
            const pos = fatSecOffset + j * 4;
            fat[i * sectorsPerFAT + j] = pos + 4 <= buf.byteLength
                ? view.getUint32(pos, true) >>> 0
                : FREESECT;
        }
    }

    function getChain(startSec: number): number[] {
        const chain: number[] = [];
        let sec = startSec;
        const maxIter = fat.length + 1;
        let iter = 0;
        while (sec !== ENDOFCHAIN && sec !== FREESECT && iter++ < maxIter) {
            chain.push(sec);
            sec = sec < fat.length ? fat[sec] : ENDOFCHAIN;
        }
        return chain;
    }

    function readChainData(chain: number[], totalSize: number): Uint8Array {
        const out = new Uint8Array(totalSize);
        let written = 0;
        for (const sec of chain) {
            const off = (sec + 1) * sectorSize;
            const bytesToCopy = Math.min(sectorSize, totalSize - written);
            if (bytesToCopy <= 0) break;
            if (off + bytesToCopy <= raw.length) {
                out.set(raw.subarray(off, off + bytesToCopy), written);
            }
            written += bytesToCopy;
        }
        return out;
    }

    // Read Directory entries
    const dirChain = getChain(firstDirSecID);
    interface DirEntry { name: string; type: number; startSec: number; size: number; }
    const entries: DirEntry[] = [];
    const dirEntrySize = 128;
    const entriesPerSector = sectorSize / dirEntrySize;

    for (const sec of dirChain) {
        const secOff = (sec + 1) * sectorSize;
        for (let i = 0; i < entriesPerSector; i++) {
            const entryOff = secOff + i * dirEntrySize;
            if (entryOff + dirEntrySize > buf.byteLength) break;
            const nameLen = view.getUint16(entryOff + 64, true);
            if (nameLen === 0) continue;

            let name = "";
            const charCount = Math.min((nameLen - 2) / 2, 31);
            for (let c = 0; c < charCount; c++) {
                name += String.fromCharCode(view.getUint16(entryOff + c * 2, true));
            }

            const type = raw[entryOff + 66];
            const startSec = view.getUint32(entryOff + 116, true) >>> 0;
            const sizeLo = view.getUint32(entryOff + 120, true) >>> 0;
            const sizeHi = view.getUint32(entryOff + 124, true) >>> 0;
            const size = sizeHi > 0 ? sizeLo + sizeHi * 0x100000000 : sizeLo;

            entries.push({ name, type, startSec, size });
        }
    }

    console.log(`[OLE2] ${entries.length} entries:`, entries.map(e => `${e.name}(${(e.size/1024/1024).toFixed(1)}MB)`).join(", "));

    // Mini FAT + Mini Stream (lazy)
    const rootEntry = entries[0];
    let miniFAT: Uint32Array | null = null;
    let miniStreamData: Uint8Array | null = null;

    function ensureMiniStream() {
        if (miniFAT) return;
        const mfChain = getChain(firstMiniFATSecID);
        miniFAT = new Uint32Array(mfChain.length * sectorsPerFAT);
        for (let i = 0; i < mfChain.length; i++) {
            const off = (mfChain[i] + 1) * sectorSize;
            for (let j = 0; j < sectorsPerFAT; j++) {
                const pos = off + j * 4;
                miniFAT[i * sectorsPerFAT + j] = pos + 4 <= buf.byteLength
                    ? view.getUint32(pos, true) >>> 0
                    : FREESECT;
            }
        }
        if (rootEntry && rootEntry.startSec !== ENDOFCHAIN) {
            miniStreamData = readChainData(getChain(rootEntry.startSec), rootEntry.size);
        }
    }

    function readMiniStream(startSec: number, totalSize: number): Uint8Array {
        ensureMiniStream();
        if (!miniFAT || !miniStreamData) throw new Error("Mini stream not available");
        const out = new Uint8Array(totalSize);
        let written = 0;
        let sec = startSec;
        let iter = 0;
        while (sec !== ENDOFCHAIN && sec !== FREESECT && written < totalSize && iter++ < miniFAT.length + 1) {
            const off = sec * miniSectorSize;
            const n = Math.min(miniSectorSize, totalSize - written);
            out.set(miniStreamData.subarray(off, off + n), written);
            written += n;
            sec = sec < miniFAT.length ? miniFAT[sec] : ENDOFCHAIN;
        }
        return out;
    }

    // Extract requested streams
    const result = new Map<string, Uint8Array>();
    const namesLow = streamNames.map(n => n.toLowerCase());

    for (const entry of entries) {
        const idx = namesLow.indexOf(entry.name.toLowerCase());
        if (idx === -1) continue;

        console.log(`[OLE2] Reading "${entry.name}": ${(entry.size/1024/1024).toFixed(1)}MB`);

        const data = entry.size < miniStreamCutoff && rootEntry
            ? readMiniStream(entry.startSec, entry.size)
            : readChainData(getChain(entry.startSec), entry.size);
        result.set(streamNames[idx], data);
    }

    return result;
}

// ─── Public API ──────────────────────────────────────────

/** Check if buffer is an OLE2 (encrypted Office) file */
export function isOLE2(header: Uint8Array): boolean {
    return header.length >= 4
        && header[0] === 0xD0
        && header[1] === 0xCF
        && header[2] === 0x11
        && header[3] === 0xE0;
}

/** Decrypt a password-protected Office file → returns the decrypted ZIP buffer */
export async function decryptOffice(buffer: ArrayBuffer, password: string): Promise<Uint8Array> {
    console.log(`[Pixso IO] decryptOffice: input size = ${(buffer.byteLength / 1024 / 1024).toFixed(1)} MB`);

    const streams = readOLE2Streams(buffer, ["EncryptionInfo", "EncryptedPackage"]);

    const encInfoData = streams.get("EncryptionInfo");
    const encPkgData = streams.get("EncryptedPackage");

    if (!encInfoData || !encPkgData) {
        throw new Error("Not a valid encrypted Office file");
    }

    console.log(`[Pixso IO] EncryptionInfo: ${encInfoData.length}B, EncryptedPackage: ${(encPkgData.length / 1024 / 1024).toFixed(1)}MB`);

    // Hex dump first 16 bytes of EncryptionInfo for verification
    const hexDump = Array.from(encInfoData.slice(0, 16)).map(b => b.toString(16).padStart(2, '0')).join(' ');
    console.log(`[Pixso IO] EncryptionInfo[0:16]: ${hexDump}`);

    const vMajor = encInfoData[0] | (encInfoData[1] << 8);
    const vMinor = encInfoData[2] | (encInfoData[3] << 8);
    console.log(`[Pixso IO] Encryption: v${vMajor}.${vMinor}`);

    if (vMajor === 4 && vMinor === 4) {
        return decryptAgile(password, parseAgileEncInfo(encInfoData), encPkgData);
    } else if (vMajor === 4 && vMinor === 3) {
        return decryptAgile(password, parseAgileEncInfo(encInfoData), encPkgData);
    } else {
        return decryptStandard(password, parseStandardEncInfo(encInfoData), encPkgData);
    }
}
