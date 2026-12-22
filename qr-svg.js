/* ==========================================================================
   Aulya Pass · Generador local de códigos QR en SVG (100 % offline / RGPD)
   Nunca envía el canal del colegio a servidores externos.
   Soporta modo Byte UTF-8 (versiones 1 a 14, nivel ECC L, hasta 458 bytes).
   ========================================================================== */
(function (global) {
  'use strict';

  // Capacidad total de codewords y estructura de bloques ECC Nivel L (ISO/IEC 18004)
  // [version]: [totalCodewords, ecPerBlock, [[numBlocks, dataCodewordsPerBlock], ...]]
  const VERSION_SPECS = {
    1:  [26,  7,  [[1, 19]]],
    2:  [44,  10, [[1, 34]]],
    3:  [70,  15, [[1, 55]]],
    4:  [100, 20, [[1, 80]]],
    5:  [134, 26, [[1, 108]]],
    6:  [172, 18, [[2, 68]]],
    7:  [196, 20, [[2, 78]]],
    8:  [242, 24, [[2, 97]]],
    9:  [292, 30, [[2, 116]]],
    10: [346, 18, [[2, 68], [2, 69]]],
    11: [404, 20, [[4, 81]]],
    12: [466, 24, [[2, 92], [2, 93]]],
    13: [532, 26, [[4, 107]]],
    14: [581, 30, [[3, 115], [1, 116]]]
  };

  const ALIGNMENT_CENTERS = {
    1: [],
    2: [6, 18],
    3: [6, 22],
    4: [6, 26],
    5: [6, 30],
    6: [6, 34],
    7: [6, 22, 38],
    8: [6, 24, 42],
    9: [6, 26, 46],
    10: [6, 28, 50],
    11: [6, 30, 54],
    12: [6, 32, 58],
    13: [6, 34, 62],
    14: [6, 26, 46, 66]
  };

  // Tablas GF(256) con polinomio primitivo 0x11d
  const GF_EXP = new Uint8Array(512);
  const GF_LOG = new Uint8Array(256);
  (function initGF() {
    let x = 1;
    for (let i = 0; i < 255; i++) {
      GF_EXP[i] = x;
      GF_LOG[x] = i;
      x <<= 1;
      if (x & 0x100) x ^= 0x11d;
    }
    for (let i = 255; i < 512; i++) {
      GF_EXP[i] = GF_EXP[i - 255];
    }
  })();

  function gfMul(a, b) {
    if (a === 0 || b === 0) return 0;
    return GF_EXP[GF_LOG[a] + GF_LOG[b]];
  }

  function rsGeneratorPoly(degree) {
    let poly = [1];
    for (let i = 0; i < degree; i++) {
      const next = new Array(poly.length + 1).fill(0);
      const factor = GF_EXP[i];
      for (let j = 0; j < poly.length; j++) {
        next[j] ^= poly[j];
        next[j + 1] ^= gfMul(poly[j], factor);
      }
      poly = next;
    }
    return poly;
  }

  function rsRemainder(data, ecCount) {
    const gen = rsGeneratorPoly(ecCount);
    const res = new Uint8Array(ecCount);
    for (let i = 0; i < data.length; i++) {
      const factor = data[i] ^ res[0];
      for (let j = 0; j < ecCount - 1; j++) {
        res[j] = res[j + 1] ^ gfMul(gen[j + 1], factor);
      }
      res[ecCount - 1] = gfMul(gen[ecCount], factor);
    }
    return res;
  }

  function utf8Bytes(str) {
    if (typeof TextEncoder !== 'undefined') {
      return Array.from(new TextEncoder().encode(String(str || '')));
    }
    const out = [];
    const s = unescape(encodeURIComponent(String(str || '')));
    for (let i = 0; i < s.length; i++) out.push(s.charCodeAt(i));
    return out;
  }

  function getDataCapacityBytes(version) {
    const spec = VERSION_SPECS[version];
    return spec[2].reduce((sum, [cnt, dc]) => sum + cnt * dc, 0);
  }

  function pickVersion(byteLen) {
    for (let v = 1; v <= 14; v++) {
      const capBits = getDataCapacityBytes(v) * 8;
      const countBits = v <= 9 ? 8 : 16;
      const neededBits = 4 + countBits + byteLen * 8;
      if (neededBits <= capBits) return v;
    }
    throw new Error('Texto demasiado largo para el generador QR local.');
  }

  function encodeDataCodewords(bytes, version) {
    const totalDataBytes = getDataCapacityBytes(version);
    const totalDataBits = totalDataBytes * 8;
    const bits = [];

    const pushBits = (val, len) => {
      for (let i = len - 1; i >= 0; i--) {
        bits.push((val >>> i) & 1);
      }
    };

    // Modo Byte: 0100
    pushBits(0b0100, 4);
    pushBits(bytes.length, version <= 9 ? 8 : 16);
    for (const b of bytes) pushBits(b, 8);

    // Terminador (hasta 4 ceros)
    const termLen = Math.min(4, totalDataBits - bits.length);
    for (let i = 0; i < termLen; i++) bits.push(0);

    // Alinear a byte
    while (bits.length % 8 !== 0) bits.push(0);

    const codewords = [];
    for (let i = 0; i < bits.length; i += 8) {
      let val = 0;
      for (let j = 0; j < 8; j++) val = (val << 1) | bits[i + j];
      codewords.push(val);
    }

    // Relleno alterno 0xEC, 0x11
    let padIdx = 0;
    while (codewords.length < totalDataBytes) {
      codewords.push(padIdx % 2 === 0 ? 0xec : 0x11);
      padIdx++;
    }
    return codewords;
  }

  function interleaveBlocks(dataCodewords, version) {
    const [, ecPerBlock, groups] = VERSION_SPECS[version];
    const dataBlocks = [];
    const ecBlocks = [];
    let offset = 0;

    for (const [count, dc] of groups) {
      for (let i = 0; i < count; i++) {
        const block = dataCodewords.slice(offset, offset + dc);
        offset += dc;
        dataBlocks.push(block);
        ecBlocks.push(rsRemainder(block, ecPerBlock));
      }
    }

    const result = [];
    const maxDataLen = Math.max(...dataBlocks.map((b) => b.length));
    for (let i = 0; i < maxDataLen; i++) {
      for (const b of dataBlocks) {
        if (i < b.length) result.push(b[i]);
      }
    }
    for (let i = 0; i < ecPerBlock; i++) {
      for (const ec of ecBlocks) {
        result.push(ec[i]);
      }
    }
    return result;
  }

  function computeFormatBits(mask) {
    // Nivel L = 01
    const data = (0b01 << 3) | mask;
    let rem = data;
    for (let i = 0; i < 10; i++) {
      rem = (rem << 1) ^ (((rem >>> 9) & 1) * 0x537);
    }
    return ((data << 10) | rem) ^ 0x5412;
  }

  function computeVersionBits(version) {
    let rem = version;
    for (let i = 0; i < 12; i++) {
      rem = (rem << 1) ^ (((rem >>> 11) & 1) * 0x1f25);
    }
    return (version << 12) | rem;
  }

  function buildQrMatrix(text) {
    const bytes = utf8Bytes(text);
    const version = pickVersion(bytes.length);
    const size = version * 4 + 17;

    const modules = Array.from({ length: size }, () => new Uint8Array(size));
    const isFunc = Array.from({ length: size }, () => new Uint8Array(size));

    const setFunc = (x, y, dark) => {
      if (x < 0 || y < 0 || x >= size || y >= size) return;
      modules[y][x] = dark ? 1 : 0;
      isFunc[y][x] = 1;
    };

    const drawFinder = (cx, cy) => {
      for (let dy = -4; dy <= 4; dy++) {
        for (let dx = -4; dx <= 4; dx++) {
          const dist = Math.max(Math.abs(dx), Math.abs(dy));
          const x = cx + dx;
          const y = cy + dy;
          if (x < 0 || y < 0 || x >= size || y >= size) continue;
          const dark = dist !== 2 && dist !== 4;
          setFunc(x, y, dark);
        }
      }
    };

    const drawAlignment = (cx, cy) => {
      for (let dy = -2; dy <= 2; dy++) {
        for (let dx = -2; dx <= 2; dx++) {
          const dist = Math.max(Math.abs(dx), Math.abs(dy));
          setFunc(cx + dx, cy + dy, dist !== 1);
        }
      }
    };

    // Patrones de búsqueda (3 esquinas)
    drawFinder(3, 3);
    drawFinder(size - 4, 3);
    drawFinder(3, size - 4);

    // Patrones de alineamiento
    const centers = ALIGNMENT_CENTERS[version] || [];
    for (let i = 0; i < centers.length; i++) {
      for (let j = 0; j < centers.length; j++) {
        const cx = centers[i];
        const cy = centers[j];
        if ((i === 0 && j === 0) || (i === 0 && j === centers.length - 1) || (i === centers.length - 1 && j === 0)) {
          continue;
        }
        drawAlignment(cx, cy);
      }
    }

    // Líneas de temporización
    for (let i = 8; i < size - 8; i++) {
      if (!isFunc[6][i]) setFunc(i, 6, i % 2 === 0);
      if (!isFunc[i][6]) setFunc(6, i, i % 2 === 0);
    }

    // Módulo oscuro fijo
    setFunc(8, size - 8, true);

    // Reservar áreas de formato
    for (let i = 0; i <= 8; i++) {
      if (i !== 6) {
        isFunc[8][i] = 1;
        isFunc[i][8] = 1;
      }
    }
    for (let i = 0; i < 8; i++) {
      isFunc[8][size - 1 - i] = 1;
      isFunc[size - 1 - i][8] = 1;
    }

    // Información de versión (version >= 7)
    if (version >= 7) {
      const vBits = computeVersionBits(version);
      for (let i = 0; i < 18; i++) {
        const bit = ((vBits >>> i) & 1) === 1;
        const a = size - 11 + (i % 3);
        const b = Math.floor(i / 3);
        setFunc(a, b, bit);
        setFunc(b, a, bit);
      }
    }

    // Colocar bits de datos + ECC en zigzag
    const dataCodewords = encodeDataCodewords(bytes, version);
    const fullCodewords = interleaveBlocks(dataCodewords, version);
    let bitIndex = 0;
    const totalBits = fullCodewords.length * 8;

    for (let right = size - 1; right >= 1; right -= 2) {
      if (right === 6) right = 5;
      const upward = ((right + 1) & 2) === 0;
      for (let vert = 0; vert < size; vert++) {
        const y = upward ? size - 1 - vert : vert;
        for (let j = 0; j < 2; j++) {
          const x = right - j;
          if (!isFunc[y][x]) {
            let dark = 0;
            if (bitIndex < totalBits) {
              dark = (fullCodewords[bitIndex >>> 3] >>> (7 - (bitIndex & 7))) & 1;
              bitIndex++;
            }
            modules[y][x] = dark;
          }
        }
      }
    }

    // Evaluar las 8 máscaras y elegir la de menor penalización
    const applyMask = (mat, mask) => {
      const out = mat.map((row) => new Uint8Array(row));
      for (let y = 0; y < size; y++) {
        for (let x = 0; x < size; x++) {
          if (isFunc[y][x]) continue;
          let inv = false;
          switch (mask) {
            case 0: inv = (x + y) % 2 === 0; break;
            case 1: inv = y % 2 === 0; break;
            case 2: inv = x % 3 === 0; break;
            case 3: inv = (x + y) % 3 === 0; break;
            case 4: inv = (Math.floor(y / 2) + Math.floor(x / 3)) % 2 === 0; break;
            case 5: inv = ((x * y) % 2) + ((x * y) % 3) === 0; break;
            case 6: inv = (((x * y) % 2) + ((x * y) % 3)) % 2 === 0; break;
            case 7: inv = (((x + y) % 2) + ((x * y) % 3)) % 2 === 0; break;
          }
          if (inv) out[y][x] ^= 1;
        }
      }
      // Escribir bits de formato
      const fBits = computeFormatBits(mask);
      for (let i = 0; i <= 5; i++) out[8][i] = (fBits >>> (14 - i)) & 1;
      out[8][7] = (fBits >>> 8) & 1;
      out[8][8] = (fBits >>> 7) & 1;
      out[7][8] = (fBits >>> 6) & 1;
      for (let i = 9; i < 15; i++) out[14 - i][8] = (fBits >>> (14 - i)) & 1;

      for (let i = 0; i < 8; i++) out[8][size - 1 - i] = (fBits >>> i) & 1;
      for (let i = 0; i < 7; i++) out[size - 1 - i][8] = (fBits >>> (14 - i)) & 1;
      out[size - 8][8] = 1;
      return out;
    };

    const penaltyScore = (mat) => {
      let score = 0;
      for (let y = 0; y < size; y++) {
        let runColor = mat[y][0];
        let runLen = 1;
        for (let x = 1; x < size; x++) {
          if (mat[y][x] === runColor) {
            runLen++;
            if (runLen === 5) score += 3;
            else if (runLen > 5) score += 1;
          } else {
            runColor = mat[y][x];
            runLen = 1;
          }
        }
      }
      for (let x = 0; x < size; x++) {
        let runColor = mat[0][x];
        let runLen = 1;
        for (let y = 1; y < size; y++) {
          if (mat[y][x] === runColor) {
            runLen++;
            if (runLen === 5) score += 3;
            else if (runLen > 5) score += 1;
          } else {
            runColor = mat[y][x];
            runLen = 1;
          }
        }
      }
      let darkCount = 0;
      for (let y = 0; y < size; y++) {
        for (let x = 0; x < size; x++) {
          darkCount += mat[y][x];
          if (x < size - 1 && y < size - 1) {
            const c = mat[y][x];
            if (c === mat[y][x + 1] && c === mat[y + 1][x] && c === mat[y + 1][x + 1]) {
              score += 3;
            }
          }
        }
      }
      const k = Math.floor(Math.abs(darkCount * 20 - size * size * 10) / (size * size));
      score += k * 10;
      return score;
    };

    let bestMat = null;
    let bestScore = Infinity;
    for (let m = 0; m < 8; m++) {
      const candidate = applyMask(modules, m);
      const sc = penaltyScore(candidate);
      if (sc < bestScore) {
        bestScore = sc;
        bestMat = candidate;
      }
    }

    return bestMat;
  }

  function toSvg(text, options = {}) {
    const mat = buildQrMatrix(text);
    const size = mat.length;
    const quiet = Number.isFinite(options.quietZone) ? options.quietZone : 4;
    const fg = options.fg || '#06244e';
    const bg = options.bg || '#ffffff';
    const px = options.size || 200;
    const total = size + quiet * 2;

    const parts = [];
    for (let y = 0; y < size; y++) {
      for (let x = 0; x < size; x++) {
        if (mat[y][x]) {
          parts.push(`M${x + quiet},${y + quiet}h1v1h-1z`);
        }
      }
    }

    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${total} ${total}" width="${px}" height="${px}" shape-rendering="crispEdges" role="img" aria-label="Código QR de aula"><rect width="${total}" height="${total}" fill="${bg}"/><path d="${parts.join('')}" fill="${fg}"/></svg>`;
  }

  global.AulyaQR = {
    buildQrMatrix,
    toSvg
  };
})(typeof window !== 'undefined' ? window : globalThis);
