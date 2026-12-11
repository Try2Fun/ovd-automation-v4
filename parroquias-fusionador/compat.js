'use strict';
// ============================================================================
// CAPA DE COMPATIBILIDAD UNIVERSAL OVD v4.0
// Permite ejecución idéntica en Windows 7 / 8 / 8.1 / 10 / 11 (32 y 64 bits)
// ============================================================================

const fs = require('fs');
const path = require('path');
const http = require('http');
const https = require('https');
const zlib = require('zlib');
const { URL } = require('url');

// 0. Polyfills de sistema de archivos y métodos JS modernos (Node 14-22 -> Node 12 / Win 7-8)
if (typeof fs.rmSync !== 'function') {
  const rmSyncCompat = function (targetPath, options) {
    const opts = options || {};
    try {
      const st = fs.lstatSync(targetPath);
      if (st.isDirectory()) {
        if (opts.recursive) {
          const items = fs.readdirSync(targetPath);
          for (let i = 0; i < items.length; i++) {
            rmSyncCompat(path.join(targetPath, items[i]), opts);
          }
        }
        fs.rmdirSync(targetPath);
      } else {
        fs.unlinkSync(targetPath);
      }
    } catch (err) {
      if (opts.force && err && err.code === 'ENOENT') return;
      throw err;
    }
  };
  fs.rmSync = rmSyncCompat;
}

if (typeof fs.rm !== 'function') {
  fs.rm = function (targetPath, options, callback) {
    const cb = typeof options === 'function' ? options : (callback || function () {});
    const opts = (options && typeof options === 'object') ? options : {};
    try {
      fs.rmSync(targetPath, opts);
      cb(null);
    } catch (err) {
      cb(err);
    }
  };
}

if (typeof String.prototype.replaceAll !== 'function') {
  String.prototype.replaceAll = function (search, replacement) {
    if (search instanceof RegExp) return this.replace(search, replacement);
    return this.split(String(search)).join(String(replacement));
  };
}

if (typeof Array.prototype.at !== 'function') {
  Array.prototype.at = function (n) {
    let i = Math.trunc(n) || 0;
    if (i < 0) i += this.length;
    return (i < 0 || i >= this.length) ? undefined : this[i];
  };
}

if (typeof String.prototype.at !== 'function') {
  String.prototype.at = function (n) {
    let i = Math.trunc(n) || 0;
    if (i < 0) i += this.length;
    return (i < 0 || i >= this.length) ? undefined : this.charAt(i);
  };
}

if (typeof Object.hasOwn !== 'function') {
  Object.hasOwn = function (obj, prop) {
    return Object.prototype.hasOwnProperty.call(obj, prop);
  };
}

// 1. Polyfill de AbortSignal.timeout para motores Node clásicos (Win 7/8/8.1)
if (typeof global.AbortSignal === 'undefined') {
  global.AbortSignal = {
    timeout(ms) {
      return { _timeoutMs: Number(ms) || 60000 };
    }
  };
} else if (typeof global.AbortSignal.timeout !== 'function') {
  global.AbortSignal.timeout = function (ms) {
    return { _timeoutMs: Number(ms) || 60000 };
  };
}

// 2. Polyfill de fetch() nativo usando http/https + soporte de redirecciones 301/302/303/307/308, cookies y gzip
function compatFetch(urlStr, opts) {
  const options = opts || {};
  const maxRedirects = 8;
  const timeoutMs = (options.signal && options.signal._timeoutMs)
    ? options.signal._timeoutMs
    : (options.timeoutMs || 120000);

  function step(currentUrl, method, headersObj, bodyBuf, redirectsLeft) {
    return new Promise((resolve, reject) => {
      let parsed;
      try {
        parsed = new URL(currentUrl);
      } catch (err) {
        return reject(err);
      }

      const isHttps = parsed.protocol === 'https:';
      const transport = isHttps ? https : http;
      const reqHeaders = {};
      if (headersObj) {
        for (const k of Object.keys(headersObj)) {
          if (headersObj[k] !== undefined && headersObj[k] !== null) {
            reqHeaders[k] = headersObj[k];
          }
        }
      }
      if (bodyBuf && reqHeaders['Content-Length'] === undefined && reqHeaders['content-length'] === undefined) {
        reqHeaders['Content-Length'] = bodyBuf.length;
      }
      if (!reqHeaders['Accept-Encoding'] && !reqHeaders['accept-encoding']) {
        reqHeaders['Accept-Encoding'] = 'gzip, deflate';
      }
      if (!reqHeaders['User-Agent'] && !reqHeaders['user-agent']) {
        reqHeaders['User-Agent'] = 'OVD-Cloud-Sync/4.0';
      }

      const reqOpts = {
        protocol: parsed.protocol,
        hostname: parsed.hostname,
        port: parsed.port || (isHttps ? 443 : 80),
        path: parsed.pathname + parsed.search,
        method,
        headers: reqHeaders,
        rejectUnauthorized: process.env.NODE_TLS_REJECT_UNAUTHORIZED !== '0'
      };

      let settled = false;
      const req = transport.request(reqOpts, res => {
        const status = res.statusCode || 0;
        const loc = res.headers.location;
        const isRedirect = (status === 301 || status === 302 || status === 303 || status === 307 || status === 308) && !!loc;

        if (isRedirect && options.redirect !== 'manual') {
          res.resume();
          if (redirectsLeft <= 0) {
            settled = true;
            return reject(new Error('Demasiadas redirecciones HTTP'));
          }
          const nextUrl = new URL(loc, currentUrl).toString();
          let nextMethod = method;
          let nextBody = bodyBuf;
          const nextHeaders = Object.assign({}, reqHeaders);
          delete nextHeaders['Content-Length'];
          delete nextHeaders['content-length'];
          delete nextHeaders['Host'];
          delete nextHeaders['host'];

          // Estándar Fetch: 301/302/303 tras POST cambia a GET sin body (requerido por Google Apps Script)
          if (status === 303 || ((status === 301 || status === 302) && method === 'POST')) {
            nextMethod = 'GET';
            nextBody = null;
            delete nextHeaders['Content-Type'];
            delete nextHeaders['content-type'];
          }

          settled = true;
          return resolve(step(nextUrl, nextMethod, nextHeaders, nextBody, redirectsLeft - 1));
        }

        const chunks = [];
        res.on('data', c => chunks.push(c));
        res.on('end', () => {
          if (settled) return;
          settled = true;
          let rawBuf = Buffer.concat(chunks);
          const enc = String(res.headers['content-encoding'] || '').toLowerCase();
          try {
            if (enc === 'gzip' && rawBuf.length > 0) {
              rawBuf = zlib.gunzipSync(rawBuf);
            } else if (enc === 'deflate' && rawBuf.length > 0) {
              try {
                rawBuf = zlib.inflateSync(rawBuf);
              } catch (_) {
                rawBuf = zlib.inflateRawSync(rawBuf);
              }
            }
          } catch (_) {}

          const rawHeaders = res.headers || {};
          const headersWrapper = {
            get(name) {
              const v = rawHeaders[String(name || '').toLowerCase()];
              if (Array.isArray(v)) return v.join(', ');
              return v !== undefined ? String(v) : null;
            },
            getSetCookie() {
              const sc = rawHeaders['set-cookie'];
              if (!sc) return [];
              return Array.isArray(sc) ? sc : [String(sc)];
            }
          };

          resolve({
            ok: status >= 200 && status < 300,
            status,
            headers: headersWrapper,
            text: async () => rawBuf.toString('utf8'),
            buffer: async () => rawBuf,
            arrayBuffer: async () => rawBuf.buffer.slice(rawBuf.byteOffset, rawBuf.byteOffset + rawBuf.byteLength)
          });
        });
        res.on('error', err => {
          if (!settled) {
            settled = true;
            reject(err);
          }
        });
      });

      req.setTimeout(timeoutMs, () => {
        if (!settled) {
          settled = true;
          req.abort();
          reject(new Error(`Tiempo de espera agotado (${Math.round(timeoutMs / 1000)}s)`));
        }
      });

      req.on('error', err => {
        if (!settled) {
          settled = true;
          reject(err);
        }
      });

      if (bodyBuf && bodyBuf.length > 0) {
        req.write(bodyBuf);
      }
      req.end();
    });
  }

  const initMethod = String(options.method || 'GET').toUpperCase();
  let initBody = null;
  if (options.body !== undefined && options.body !== null) {
    initBody = Buffer.isBuffer(options.body) ? options.body : Buffer.from(String(options.body), 'utf8');
  }

  return step(urlStr, initMethod, options.headers || {}, initBody, maxRedirects);
}

if (typeof global.fetch !== 'function') {
  global.fetch = compatFetch;
}

// 3. Formato numérico y de fecha venezolano determinista (independiente del idioma/ICU de Windows)
try {
  if ((1000).toLocaleString('es-VE') !== '1.000') {
    const origNumLocale = Number.prototype.toLocaleString;
    Number.prototype.toLocaleString = function (loc, opts) {
      if (loc === 'es-VE') {
        const n = Number(this) || 0;
        const sign = n < 0 ? '-' : '';
        const minDec = (opts && opts.minimumFractionDigits) || 0;
        const maxDec = (opts && opts.maximumFractionDigits !== undefined) ? opts.maximumFractionDigits : minDec;
        const fixed = Math.abs(n).toFixed(maxDec);
        const parts = fixed.split('.');
        const intStr = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.');
        if (!parts[1]) return sign + intStr;
        let decStr = parts[1];
        while (decStr.length > minDec && decStr.charAt(decStr.length - 1) === '0') {
          decStr = decStr.slice(0, -1);
        }
        return decStr ? `${sign}${intStr},${decStr}` : `${sign}${intStr}`;
      }
      return origNumLocale.apply(this, arguments);
    };
  }

  if (new Date(2026, 11, 1).toLocaleDateString('es-VE', { day: '2-digit', month: '2-digit', year: 'numeric' }) !== '01/12/2026') {
    const origDateLocale = Date.prototype.toLocaleDateString;
    Date.prototype.toLocaleDateString = function (loc) {
      if (loc === 'es-VE') {
        const dd = String(this.getDate()).padStart(2, '0');
        const mm = String(this.getMonth() + 1).padStart(2, '0');
        const yyyy = this.getFullYear();
        return `${dd}/${mm}/${yyyy}`;
      }
      return origDateLocale.apply(this, arguments);
    };
  }
} catch (_) {}

module.exports = { compatFetch };
