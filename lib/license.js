import { CONFIG } from './config.js';

const STORAGE_KEY = 'diffsheet_pro_license_v1';

export function maskKey(key) {
  const s = String(key || '').trim();
  if (s.length <= 8) return '****';
  return `${s.slice(0, 4)}-****-${s.slice(-4)}`;
}

async function readSaved() {
  if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.local) {
    const obj = await chrome.storage.local.get(STORAGE_KEY);
    return obj && obj[STORAGE_KEY];
  }
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEY) || 'null');
  } catch (_) {
    return null;
  }
}

async function writeSaved(val) {
  if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.local) {
    if (val) await chrome.storage.local.set({ [STORAGE_KEY]: val });
    else await chrome.storage.local.remove(STORAGE_KEY);
    return;
  }
  try {
    if (val) localStorage.setItem(STORAGE_KEY, JSON.stringify(val));
    else localStorage.removeItem(STORAGE_KEY);
  } catch (_) {}
}

export async function getLicenseState() {
  if (CONFIG.DEV_PREVIEW_PRO) return { isPro: true, mode: 'dev', maskedKey: 'DEV-PREVIEW' };
  const saved = await readSaved();
  if (saved && saved.valid && saved.key) {
    return { isPro: true, mode: 'gumroad', maskedKey: maskKey(saved.key) };
  }
  return { isPro: false, mode: 'free', maskedKey: '' };
}

export async function activateLicense(rawKey) {
  const key = String(rawKey || '').trim();
  if (key.length < 8 || key.length > 128) {
    return { ok: false, message: 'Please enter a valid Gumroad license key.' };
  }
  if (!CONFIG.GUMROAD_PRODUCT_ID || CONFIG.GUMROAD_PRODUCT_ID.startsWith('REPLACE_WITH_')) {
    return { ok: false, message: 'License product ID is not configured yet.' };
  }

  try {
    let resp = null;
    try {
      resp = await fetch(CONFIG.PROXY_VERIFY_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ license_key: key, product_id: CONFIG.GUMROAD_PRODUCT_ID })
      });
    } catch (_) {
      resp = null;
    }

    // Direct Gumroad fallback (works in Edge extension host_permissions when proxy is unreachable)
    const ct = resp ? String(resp.headers.get('content-type') || '') : '';
    if (!resp || resp.status >= 500 || (resp.status === 404 && !ct.includes('application/json'))) {
      const form = new URLSearchParams();
      form.set('product_id', CONFIG.GUMROAD_PRODUCT_ID);
      form.set('license_key', key);
      form.set('increment_uses_count', 'true');
      resp = await fetch('https://api.gumroad.com/v2/licenses/verify', {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: form.toString()
      });
    }

    const data = await resp.json().catch(() => ({}));
    if (resp.ok && (data.valid || data.success)) {
      const p = data.purchase || {};
      if (p.refunded || p.chargebacked || p.disputed) {
        return { ok: false, message: 'This license key was refunded or disputed.' };
      }
      await writeSaved({ valid: true, key, verifiedAt: Date.now() });
      return { ok: true, message: 'DiffSheet Pro Lifetime unlocked!', maskedKey: maskKey(key) };
    }
    return { ok: false, message: data.message || 'License key not recognized for DiffSheet Pro.' };
  } catch (err) {
    return { ok: false, message: 'Network error while verifying key. Please check your connection.' };
  }
}

export async function deactivateLicense() {
  await writeSaved(null);
  return { isPro: false, mode: 'free', maskedKey: '' };
}
