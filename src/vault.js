/* RaduuVault: the Claude API key is stored only encrypted with a PIN (AES-GCM 256, key from PBKDF2-SHA-256,
   310 000 iterations, random salt and IV). The plain key lives only in this pane's memory after unlocking and
   is never written to disk, logged or sent anywhere except the x-api-key header to api.anthropic.com. */

const RaduuVault = (() => {
  const STORE = "raduu.vault";
  const ITER = 310000;
  let plain = null;
  let idleTimer = null;
  const IDLE_MS = 30 * 60 * 1000;          // lock again after 30 minutes without use

  const enc = new TextEncoder(), dec = new TextDecoder();
  const b64 = (buf) => btoa(String.fromCharCode.apply(null, new Uint8Array(buf)));
  const unb64 = (s) => Uint8Array.from(atob(s), (ch) => ch.charCodeAt(0));

  async function derive(pin, salt) {
    const base = await crypto.subtle.importKey("raw", enc.encode(pin), "PBKDF2", false, ["deriveKey"]);
    return crypto.subtle.deriveKey({ name: "PBKDF2", salt: salt, iterations: ITER, hash: "SHA-256" },
      base, { name: "AES-GCM", length: 256 }, false, ["encrypt", "decrypt"]);
  }

  function touch() {
    clearTimeout(idleTimer);
    idleTimer = setTimeout(lock, IDLE_MS);
  }

  function stored() {
    try { return JSON.parse(localStorage.getItem(STORE) || "null"); } catch (e) { return null; }
  }

  /* Remove any plain-text key left by version 1 of the add-in. */
  function purgeLegacy() {
    try {
      const cfg = JSON.parse(localStorage.getItem("raduu.config") || "{}");
      if (cfg.apiKey) { delete cfg.apiKey; localStorage.setItem("raduu.config", JSON.stringify(cfg)); return true; }
    } catch (e) { /* nothing to purge */ }
    return false;
  }

  async function save(apiKey, pin) {
    if (!/^sk-ant-[A-Za-z0-9_\-]{20,}$/.test(apiKey)) throw new Error("Cheia nu arată ca o cheie API Claude (sk-ant-…).");
    if (!pin || pin.length < 6) throw new Error("Alege un PIN de cel puțin 6 caractere.");
    const salt = crypto.getRandomValues(new Uint8Array(16));
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const k = await derive(pin, salt);
    const ct = await crypto.subtle.encrypt({ name: "AES-GCM", iv: iv }, k, enc.encode(apiKey));
    localStorage.setItem(STORE, JSON.stringify({ v: 1, salt: b64(salt), iv: b64(iv), ct: b64(ct) }));
    purgeLegacy();
    plain = apiKey;
    touch();
  }

  async function unlock(pin) {
    const s = stored();
    if (!s) throw new Error("Nu există încă o cheie salvată.");
    try {
      const k = await derive(pin, unb64(s.salt));
      const pt = await crypto.subtle.decrypt({ name: "AES-GCM", iv: unb64(s.iv) }, k, unb64(s.ct));
      plain = dec.decode(pt);
      touch();
    } catch (e) {
      throw new Error("PIN greșit.");
    }
  }

  function lock() { plain = null; clearTimeout(idleTimer); }
  function forget() { lock(); localStorage.removeItem(STORE); purgeLegacy(); }
  function key() { if (plain) touch(); return plain; }
  function hasKey() { return !!stored(); }
  function unlocked() { return !!plain; }

  return { save, unlock, lock, forget, key, hasKey, unlocked, purgeLegacy };
})();
