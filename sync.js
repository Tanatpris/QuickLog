/* =========================================================
   QuickSlipSync — Encrypted 6-Digit P2P Direct Sync
   WebRTC (PeerJS on-demand) + AES-GCM 256-bit (Web Crypto)
   Zero backend server required; financial data never stored in cloud.
   ========================================================= */

(function (global) {
  'use strict';

  const PEERJS_CDNS = [
    'https://unpkg.com/peerjs@1.5.4/dist/peerjs.min.js',
    'https://cdn.jsdelivr.net/npm/peerjs@1.5.4/dist/peerjs.min.js'
  ];

  const CHUNK_SIZE = 32768; // 32 KB per WebRTC chunk (safe on iOS Safari)
  const SESSION_TTL_MS = 5 * 60 * 1000; // 5 minutes
  const CONNECT_TIMEOUT_MS = 20000; // 20 seconds

  const PEER_CONFIG = {
    debug: 0,
    config: {
      iceServers: [
        { urls: 'stun:stun.l.google.com:19302' },
        { urls: 'stun:stun1.l.google.com:19302' }
      ]
    }
  };

  let peerJsPromise = null;

  /* ==================== On-demand PeerJS Loader ==================== */

  function loadScript(src) {
    return new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = src;
      s.async = true;
      s.onload = () => resolve();
      s.onerror = () => {
        s.remove();
        reject(new Error('โหลดไลบรารีไม่สำเร็จ'));
      };
      document.head.appendChild(s);
    });
  }

  async function ensurePeerJS() {
    if (typeof global.Peer === 'function') return global.Peer;
    if (!navigator.onLine) {
      throw new Error('ไม่มีการเชื่อมต่ออินเทอร์เน็ต กรุณาต่อเน็ตทั้ง 2 เครื่องก่อนซิงก์');
    }
    if (peerJsPromise) return peerJsPromise;

    peerJsPromise = (async () => {
      for (const url of PEERJS_CDNS) {
        try {
          await loadScript(url);
          if (typeof global.Peer === 'function') return global.Peer;
        } catch (_) {
          // Try fallback CDN
        }
      }
      peerJsPromise = null;
      throw new Error('ไม่สามารถโหลดตัวเชื่อมต่อ P2P ได้ กรุณาตรวจสอบอินเทอร์เน็ตแล้วลองใหม่');
    })();

    return peerJsPromise;
  }

  /* ==================== Crypto Helpers (AES-GCM 256) ==================== */

  function ensureCrypto() {
    if (!global.crypto || !global.crypto.subtle) {
      throw new Error('เบราว์เซอร์นี้ต้องเปิดผ่าน HTTPS (หรือ localhost) เพื่อใช้งานการเข้ารหัส');
    }
    return global.crypto;
  }

  function generateCode() {
    const cryptoObj = global.crypto;
    if (cryptoObj && cryptoObj.getRandomValues) {
      const buf = new Uint32Array(1);
      cryptoObj.getRandomValues(buf);
      return String(buf[0] % 1000000).padStart(6, '0');
    }
    return String(Math.floor(Math.random() * 1000000)).padStart(6, '0');
  }

  function bytesToBase64(bytes) {
    let binary = '';
    const step = 0x8000;
    for (let i = 0; i < bytes.length; i += step) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + step));
    }
    return btoa(binary);
  }

  function base64ToBytes(b64) {
    const binary = atob(b64);
    const out = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) {
      out[i] = binary.charCodeAt(i);
    }
    return out;
  }

  async function derivePeerId(code) {
    const cryptoObj = ensureCrypto();
    const data = new TextEncoder().encode('quicklog-p2p-room-v1:' + code);
    const hashBuf = await cryptoObj.subtle.digest('SHA-256', data);
    const hashArr = Array.from(new Uint8Array(hashBuf));
    const hex = hashArr.map((b) => b.toString(16).padStart(2, '0')).join('');
    return 'qlp2p-' + hex.slice(0, 24);
  }

  async function deriveAesKey(code, saltBytes) {
    const cryptoObj = ensureCrypto();
    const rawKey = await cryptoObj.subtle.importKey(
      'raw',
      new TextEncoder().encode('quicklog-e2ee-v1:' + code),
      { name: 'PBKDF2' },
      false,
      ['deriveKey']
    );
    return cryptoObj.subtle.deriveKey(
      {
        name: 'PBKDF2',
        salt: saltBytes,
        iterations: 100000,
        hash: 'SHA-256'
      },
      rawKey,
      { name: 'AES-GCM', length: 256 },
      false,
      ['encrypt', 'decrypt']
    );
  }

  async function encryptPayload(jsonText, code) {
    const cryptoObj = ensureCrypto();
    const salt = new Uint8Array(16);
    const iv = new Uint8Array(12);
    cryptoObj.getRandomValues(salt);
    cryptoObj.getRandomValues(iv);

    const key = await deriveAesKey(code, salt);
    const plainBytes = new TextEncoder().encode(jsonText);
    const cipherBuf = await cryptoObj.subtle.encrypt({ name: 'AES-GCM', iv }, key, plainBytes);

    return {
      salt: bytesToBase64(salt),
      iv: bytesToBase64(iv),
      cipherBase64: bytesToBase64(new Uint8Array(cipherBuf))
    };
  }

  async function decryptPayload(saltB64, ivB64, cipherB64, code) {
    const cryptoObj = ensureCrypto();
    const salt = base64ToBytes(saltB64);
    const iv = base64ToBytes(ivB64);
    const cipherBytes = base64ToBytes(cipherB64);

    const key = await deriveAesKey(code, salt);
    try {
      const plainBuf = await cryptoObj.subtle.decrypt({ name: 'AES-GCM', iv }, key, cipherBytes);
      return new TextDecoder().decode(plainBuf);
    } catch (_) {
      throw new Error('ถอดรหัสข้อมูลไม่สำเร็จ รหัส 6 หลักอาจไม่ถูกต้องหรือข้อมูลเสียหาย');
    }
  }

  /* ==================== Sender Session (Phone -> PC) ==================== */

  async function startSenderSession(getPayloadJson, callbacks) {
    const cb = callbacks || {};
    const onStatus = cb.onStatus || (() => {});
    const onProgress = cb.onProgress || (() => {});
    const onComplete = cb.onComplete || (() => {});
    const onError = cb.onError || (() => {});

    const PeerCtor = await ensurePeerJS();
    const code = generateCode();
    const peerId = await derivePeerId(code);

    let closed = false;
    let ttlTimer = null;
    let peer = null;

    function destroy() {
      if (closed) return;
      closed = true;
      if (ttlTimer) clearTimeout(ttlTimer);
      try {
        if (peer && !peer.destroyed) peer.destroy();
      } catch (_) {}
    }

    onStatus('กำลังสร้างรหัสเชื่อมต่อที่เข้ารหัส...');

    await new Promise((resolve, reject) => {
      peer = new PeerCtor(peerId, PEER_CONFIG);

      const openTimeout = setTimeout(() => {
        destroy();
        reject(new Error('เชื่อมต่อเซิร์ฟเวอร์จับคู่ช้าเกินไป กรุณาลองใหม่อีกครั้ง'));
      }, CONNECT_TIMEOUT_MS);

      peer.on('open', () => {
        clearTimeout(openTimeout);
        resolve();
      });

      peer.on('error', (err) => {
        clearTimeout(openTimeout);
        const msg =
          err && err.type === 'unavailable-id'
            ? 'รหัสซ้ำชั่วคราว กรุณากดสร้างรหัสใหม่อีกครั้ง'
            : 'การเชื่อมต่อขัดข้อง: ' + ((err && err.message) || (err && err.type) || 'ไม่ทราบสาเหตุ');
        if (!closed) {
          onError(msg);
          destroy();
        }
        reject(new Error(msg));
      });
    });

    ttlTimer = setTimeout(() => {
      if (!closed) {
        onError('รหัสหมดอายุหลังเปิดครบ 5 นาที กรุณากดสร้างรหัสใหม่');
        destroy();
      }
    }, SESSION_TTL_MS);

    onStatus('พร้อมแล้ว! พิมพ์รหัส 6 หลักนี้บนอีกเครื่อง');

    peer.on('connection', (conn) => {
      if (closed) return;
      onStatus('พบอีกเครื่องแล้ว กำลังเข้ารหัสและส่งข้อมูล...');

      conn.on('open', async () => {
        try {
          const jsonText = getPayloadJson();
          const encrypted = await encryptPayload(jsonText, code);
          const totalLen = encrypted.cipherBase64.length;
          const totalChunks = Math.max(1, Math.ceil(totalLen / CHUNK_SIZE));

          conn.send({
            type: 'meta',
            salt: encrypted.salt,
            iv: encrypted.iv,
            totalChunks,
            totalBytes: totalLen
          });

          for (let i = 0; i < totalChunks; i++) {
            if (closed) return;
            const slice = encrypted.cipherBase64.slice(i * CHUNK_SIZE, (i + 1) * CHUNK_SIZE);
            conn.send({ type: 'chunk', index: i, data: slice });
            onProgress(Math.round(((i + 1) / totalChunks) * 100));

            // Yield & respect DataChannel buffer so iOS Safari stays stable
            const dc = conn.dataChannel;
            if (dc && dc.bufferedAmount > 256 * 1024) {
              await new Promise((r) => setTimeout(r, 40));
            } else if (i % 6 === 5) {
              await new Promise((r) => setTimeout(r, 8));
            }
          }

          conn.send({ type: 'done' });
          onStatus('ส่งข้อมูลครบแล้ว กำลังรอการยืนยันจากอีกเครื่อง...');
        } catch (err) {
          onError(err.message || 'ส่งข้อมูลไม่สำเร็จ');
          destroy();
        }
      });

      conn.on('data', (msg) => {
        if (msg && msg.type === 'ack') {
          onProgress(100);
          onComplete();
          setTimeout(destroy, 400);
        }
      });

      conn.on('error', () => {
        if (!closed) {
          onError('การส่งข้อมูลขาดการเชื่อมต่อ กรุณาลองใหม่');
          destroy();
        }
      });
    });

    return { code, destroy };
  }

  /* ==================== Receiver Session (PC <- Phone) ==================== */

  async function startReceiverSession(rawCode, callbacks) {
    const cb = callbacks || {};
    const onStatus = cb.onStatus || (() => {});
    const onProgress = cb.onProgress || (() => {});
    const onReceived = cb.onReceived || (() => {});
    const onError = cb.onError || (() => {});

    const cleanCode = String(rawCode || '').replace(/\D/g, '');
    if (cleanCode.length !== 6) {
      throw new Error('กรุณากรอกรหัส 6 หลักให้ครบถ้วน');
    }

    const PeerCtor = await ensurePeerJS();
    const targetPeerId = await derivePeerId(cleanCode);

    let closed = false;
    let connectTimer = null;
    let peer = null;
    let conn = null;

    function destroy() {
      if (closed) return;
      closed = true;
      if (connectTimer) clearTimeout(connectTimer);
      try {
        if (conn && conn.open) conn.close();
      } catch (_) {}
      try {
        if (peer && !peer.destroyed) peer.destroy();
      } catch (_) {}
    }

    onStatus('กำลังเชื่อมต่อกับเครื่องส่ง...');

    peer = new PeerCtor(PEER_CONFIG);

    connectTimer = setTimeout(() => {
      if (!closed) {
        onError('เชื่อมต่อไม่สำเร็จ: ไม่พบรหัสนี้หรืออีกเครื่องปิดหน้าจอไปแล้ว');
        destroy();
      }
    }, CONNECT_TIMEOUT_MS);

    peer.on('open', () => {
      if (closed) return;
      conn = peer.connect(targetPeerId, { reliable: true });

      let meta = null;
      let chunks = [];
      let receivedCount = 0;

      conn.on('open', () => {
        if (closed) return;
        clearTimeout(connectTimer);
        onStatus('เชื่อมต่อสำเร็จ! กำลังรับข้อมูลที่เข้ารหัส...');
      });

      conn.on('data', async (msg) => {
        if (closed || !msg || typeof msg !== 'object') return;

        if (msg.type === 'meta') {
          meta = msg;
          chunks = new Array(msg.totalChunks);
          receivedCount = 0;
          onProgress(1);
          return;
        }

        if (msg.type === 'chunk' && meta) {
          if (chunks[msg.index] === undefined) {
            chunks[msg.index] = msg.data;
            receivedCount++;
            onProgress(Math.min(99, Math.round((receivedCount / meta.totalChunks) * 100)));
          }
          return;
        }

        if (msg.type === 'done' && meta) {
          try {
            onStatus('กำลังถอดรหัสและตรวจสอบข้อมูล...');
            const fullCipher = chunks.join('');
            const jsonText = await decryptPayload(meta.salt, meta.iv, fullCipher, cleanCode);
            try {
              conn.send({ type: 'ack' });
            } catch (_) {}
            onProgress(100);
            onReceived(jsonText);
            setTimeout(destroy, 400);
          } catch (err) {
            onError(err.message || 'ถอดรหัสข้อมูลไม่สำเร็จ');
            destroy();
          }
        }
      });

      conn.on('error', () => {
        if (!closed) {
          onError('ไม่สามารถรับข้อมูลได้ กรุณาตรวจสอบรหัสแล้วลองใหม่');
          destroy();
        }
      });

      conn.on('close', () => {
        if (!closed && (!meta || receivedCount < meta.totalChunks)) {
          onError('อีกเครื่องตัดการเชื่อมต่อก่อนส่งข้อมูลเสร็จ');
          destroy();
        }
      });
    });

    peer.on('error', (err) => {
      if (closed) return;
      const msg =
        err && err.type === 'peer-unavailable'
          ? 'ไม่พบรหัส 6 หลักนี้ กรุณาตรวจสอบว่าอีกเครื่องเปิดหน้าส่งข้อมูลค้างไว้อยู่'
          : 'เชื่อมต่อไม่สำเร็จ: ' + ((err && err.message) || (err && err.type) || 'ไม่ทราบสาเหตุ');
      onError(msg);
      destroy();
    });

    return { destroy };
  }

  global.QuickSlipSync = {
    startSenderSession,
    startReceiverSession
  };
})(window);
