// Inicio de sesión con Google Identity Services (token de acceso en el navegador).
import { CONFIG } from './config.js';

let accessToken = null;
let expiresAt = 0;
let tokenClient = null;

const KEY = 'testigos.token';

(function restore() {
  try {
    const raw = sessionStorage.getItem(KEY);
    if (!raw) return;
    const t = JSON.parse(raw);
    if (t && t.expiresAt > Date.now() + 60_000) { accessToken = t.token; expiresAt = t.expiresAt; }
  } catch { /* sin almacenamiento disponible */ }
})();

function persist() {
  try { sessionStorage.setItem(KEY, JSON.stringify({ token: accessToken, expiresAt })); } catch { /* ignorar */ }
}

export function hasValidToken() {
  return !!accessToken && Date.now() < expiresAt - 60_000;
}

export function currentToken() {
  return hasValidToken() ? accessToken : null;
}

function waitForGis(timeoutMs = 10_000) {
  return new Promise((resolve, reject) => {
    const t0 = Date.now();
    (function check() {
      if (window.google && google.accounts && google.accounts.oauth2) return resolve();
      if (Date.now() - t0 > timeoutMs) return reject(new Error('No cargó el inicio de sesión de Google. Revisa tu conexión y recarga la página.'));
      setTimeout(check, 100);
    })();
  });
}

/** Debe llamarse desde un clic del usuario (Google abre una ventana). */
export async function signIn() {
  if (!CONFIG.CLIENT_ID) throw new Error('Falta CLIENT_ID en js/config.js (ver docs/PUESTA_EN_MARCHA.md).');
  await waitForGis();
  return new Promise((resolve, reject) => {
    tokenClient = google.accounts.oauth2.initTokenClient({
      client_id: CONFIG.CLIENT_ID,
      scope: CONFIG.SCOPES,
      login_hint: CONFIG.ADMIN_EMAIL,
      callback: (resp) => {
        if (resp.error) return reject(new Error('Google no autorizó el acceso: ' + resp.error));
        accessToken = resp.access_token;
        expiresAt = Date.now() + (Number(resp.expires_in) || 3600) * 1000;
        persist();
        resolve(accessToken);
      },
      error_callback: (err) => reject(new Error(err && err.message ? err.message : 'Se cerró la ventana de inicio de sesión.')),
    });
    tokenClient.requestAccessToken({ prompt: hasValidToken() ? '' : 'consent' });
  });
}

export function signOut() {
  if (accessToken && window.google && google.accounts && google.accounts.oauth2) {
    try { google.accounts.oauth2.revoke(accessToken, () => {}); } catch { /* ignorar */ }
  }
  accessToken = null; expiresAt = 0;
  try { sessionStorage.removeItem(KEY); } catch { /* ignorar */ }
}

export function msUntilExpiry() {
  return accessToken ? expiresAt - Date.now() : 0;
}
