/* District Jerseys – shared code for the player portal and the admin page. */
window.DJ = (() => {
  const CLUSTERS = [
    { id: "A", name: "Cluster A", color: "Blue",  accent: "#2F6BFF", ink: "#FFFFFF", jersey: "#1F5BEB", trim: "#FFFFFF", text: "#FFFFFF", soft: "rgba(47,107,255,.16)" },
    { id: "B", name: "Cluster B", color: "Green", accent: "#22B26A", ink: "#FFFFFF", jersey: "#1E9E5A", trim: "#FFFFFF", text: "#FFFFFF", soft: "rgba(34,178,106,.16)" },
    { id: "C", name: "Cluster C", color: "White", accent: "#E9EEF5", ink: "#0C1018", jersey: "#F4F6FA", trim: "#1B2A4A", text: "#1B2A4A", soft: "rgba(233,238,245,.12)" },
    { id: "D", name: "Cluster D", color: "Red",   accent: "#E5323B", ink: "#FFFFFF", jersey: "#D7262E", trim: "#FFFFFF", text: "#FFFFFF", soft: "rgba(229,50,59,.16)" }
  ];
  const byId = id => CLUSTERS.find(c => c.id === id) || null;
  const STYLES = { basketball: "Basketball", volleyball: "Volleyball (Women's)", volleyball_men: "Volleyball (Men's) / Badminton" };
  const STYLE_KEYS = Object.keys(STYLES);
  const ITEMS = { upper: "Upper jersey only", full: "Full jersey" };
  const SLEEVE = { with: "With sleeves", without: "Sleeveless" };
  const POCKET = { with: "With pockets", without: "Without pockets" };
  const SIZES = ["XS", "S", "M", "L", "XL", "2XL", "3XL", "4XL"];
  const PRICE_LABEL = { full_pockets: "Full jersey with pockets", full: "Full jersey without pockets", upper: "Upper jersey only" };
  const PRICE_KEYS = ["full_pockets", "full", "upper"];
  const DEFAULT_PRICES = { upper: 40, full: 70, full_pockets: 80 };
  const defaultSleeve = st => st === "basketball" ? "without" : "with";

  const API_URL = String((window.DJ_CONFIG || {}).apiUrl || "").trim();

  const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const priceKey = (items, pockets) => items === "full" ? (pockets === "with" ? "full_pockets" : "full") : items;
  const price = (e, prices) => (prices || DEFAULT_PRICES)[priceKey(e.items, e.pockets)] || 0;
  const aed = n => Number(n || 0).toLocaleString("en-US") + " AED";

  function fmtDeadline(ms, long) {
    const d = new Date(ms);
    const day = d.toLocaleDateString("en-GB", { timeZone: "Asia/Dubai", weekday: long ? "long" : undefined, day: "numeric", month: "long", year: "numeric" });
    const time = d.toLocaleTimeString("en-US", { timeZone: "Asia/Dubai", hour: "numeric", minute: "2-digit" });
    return long ? `${day}, ${time} (UAE time)` : day;
  }

  function theme(id) {
    const c = byId(id), r = document.documentElement.style;
    if (!c) { ["--accent", "--accent-ink", "--accent-soft"].forEach(k => r.removeProperty(k)); document.documentElement.dataset.cluster = ""; return; }
    r.setProperty("--accent", c.accent); r.setProperty("--accent-ink", c.ink); r.setProperty("--accent-soft", c.soft);
    document.documentElement.dataset.cluster = c.id;
  }

  // ---------- connection to the Google Apps Script ----------
  async function load() {
    if (!API_URL) throw { code: "not_configured" };
    let res;
    try { res = await fetch(API_URL + (API_URL.includes("?") ? "&" : "?") + "t=" + Date.now()); }
    catch { throw { code: "network" }; }
    const text = await res.text();
    let j = null; try { j = JSON.parse(text); } catch {}
    if (!j || !j.ok) throw { code: "script", message: diagnose(text) };
    return j;
  }
  async function design(cluster, style, stamp) {
    const key = `dj-design:${cluster}:${style}:${stamp}`;
    try { const c = sessionStorage.getItem(key); if (c) return c; } catch {}
    const res = await fetch(API_URL + (API_URL.includes("?") ? "&" : "?") + "design=" + encodeURIComponent(cluster + ":" + style) + "&v=" + encodeURIComponent(stamp));
    const j = await res.json();
    if (!j || !j.ok) throw { code: "not_found" };
    const url = `data:${j.mime};base64,${j.data}`;
    try { sessionStorage.setItem(key, url); } catch {}
    return url;
  }
  async function post(action, payload = {}) {
    if (!API_URL) throw { code: "not_configured" };
    let res;
    try { res = await fetch(API_URL, { method: "POST", body: JSON.stringify({ action, ...payload }) }); }
    catch { throw { code: "network" }; }
    const text = await res.text();
    let j = null; try { j = JSON.parse(text); } catch {}
    if (!j) throw { code: "script", message: diagnose(text) };
    if (!j.ok) throw { code: j.error || "error", message: j.message };
    return j;
  }
  function diagnose(text) {
    const t = String(text || "");
    if (/authori[sz]ation is required/i.test(t)) return "The Google script needs permission (Drive). Organiser: run authorizeDrive in Apps Script and allow access.";
    if (/accounts\.google\.com|ServiceLogin/i.test(t)) return "The Google script isn't public. Organiser: set the deployment's access to Anyone.";
    if (/Script function not found/i.test(t)) return "The Google script is missing its code. Organiser: paste Code.gs and deploy a new version.";
    return "";
  }
  const ERR = {
    not_configured: "The order list isn't connected yet. Please try again later.",
    network: "Couldn't reach the order list. Check your connection and try again.",
    closed: "The deadline has passed, so entries can no longer be added or changed.",
    bad_pin: "That PIN doesn't match this entry.",
    not_found: "That entry no longer exists.",
    invalid: "Some details weren't accepted. Please check the form and try again.",
    busy: "Lots of people are saving right now. Please try again in a moment.",
    bad_login: "Wrong password, or you're not allowed to do that.",
    not_set: "This login hasn't been set up yet. Ask the super admin to set its password.",
    bad_file: "That file type isn't supported. Use a photo or screenshot (JPG/PNG) or a PDF.",
    too_large: "That file is too large. Please use a file under 8 MB.",
    drive: "Google Drive didn't accept the file. Please tell the organiser."
  };
  const errText = err => (err && err.message) || ERR[err && err.code] || "Something went wrong. Please try again.";

  // ---------- files (proofs, designs) ----------
  function readFile(file, { allowPdf = true, maxPx = 1800 } = {}) {
    return new Promise((resolve, reject) => {
      if (!file) return reject({ code: "bad_file" });
      const isPdf = file.type === "application/pdf";
      if (!(/^image\//.test(file.type) || (allowPdf && isPdf))) return reject({ code: "bad_file" });
      const toB64 = blob => new Promise((res, rej) => { const fr = new FileReader(); fr.onload = () => res(String(fr.result).split(",")[1]); fr.onerror = rej; fr.readAsDataURL(blob); });
      const raw = () => file.size > 8 * 1024 * 1024 ? reject({ code: "too_large" })
        : toB64(file).then(data => resolve({ fileName: file.name, mimeType: file.type || "image/jpeg", data, preview: isPdf ? "" : URL.createObjectURL(file) }), reject);
      if (isPdf || file.type === "image/gif" || file.type === "image/png" && maxPx > 2400) return raw();
      const url = URL.createObjectURL(file), img = new Image();
      img.onload = () => {
        const sc = Math.min(1, maxPx / Math.max(img.width, img.height));
        const c = document.createElement("canvas"); c.width = Math.round(img.width * sc); c.height = Math.round(img.height * sc);
        const g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height);
        c.toBlob(b => { if (!b) return raw(); toB64(b).then(data => resolve({ fileName: file.name.replace(/\.[^.]+$/, "") + ".jpg", mimeType: "image/jpeg", data, preview: url }), reject); }, "image/jpeg", 0.85);
      };
      img.onerror = () => { URL.revokeObjectURL(url); raw(); };
      img.src = url;
    });
  }

  // ---------- jersey drawing (back view) ----------
  function jerseySvg(o) {
    const c = byId(o.cluster) || CLUSTERS[0];
    const J = c.jersey, T = c.trim, X = c.text;
    const sleeved = o.sleeves ? o.sleeves === "with" : defaultSleeve(o.style) === "with";
    const longShorts = o.style === "basketball";
    const upOp = !o.items || o.items === "upper" || o.items === "full" ? 1 : .14;
    const shOp = !o.items || o.items === "full" ? 1 : .14;
    const name = String(o.name || "NAME").toUpperCase().slice(0, 14);
    const num = o.number === "" || o.number == null ? "00" : String(o.number);
    const fit = name.length > 9 ? ' textLength="150" lengthAdjust="spacingAndGlyphs"' : "";
    const tank = `<path d="M98,30 Q150,46 202,30 L222,34 Q226,82 252,102 L252,242 L48,242 L48,102 Q74,82 78,34 Z" fill="${J}"/>
      <path d="M40,150 Q95,175 135,250 L120,250 Q88,190 40,166 Z" fill="${T}" opacity=".55"/><path d="M260,150 Q205,175 165,250 L180,250 Q212,190 260,166 Z" fill="${T}" opacity=".55"/>
      <path d="M98,30 Q150,46 202,30" fill="none" stroke="${T}" stroke-width="8" stroke-linecap="round"/>
      <path d="M222,34 Q226,82 252,102" fill="none" stroke="${T}" stroke-width="7" stroke-linecap="round"/><path d="M78,34 Q74,82 48,102" fill="none" stroke="${T}" stroke-width="7" stroke-linecap="round"/>`;
    const tee = `<path d="M100,30 L58,46 L18,106 L52,124 L62,104 Z" fill="${J}"/><path d="M200,30 L242,46 L282,106 L248,124 L238,104 Z" fill="${J}"/>
      <path d="M18,106 L52,124 M282,106 L248,124" stroke="${T}" stroke-width="6" stroke-linecap="round"/>
      <path d="M100,30 Q150,46 200,30 L240,46 L240,242 L60,242 L60,46 Z" fill="${J}"/>
      <path d="M58,150 Q100,172 135,250 L120,250 Q92,190 58,166 Z" fill="${T}" opacity=".55"/><path d="M242,150 Q200,172 165,250 L180,250 Q208,190 242,166 Z" fill="${T}" opacity=".55"/>
      <path d="M100,30 Q150,46 200,30" fill="none" stroke="${T}" stroke-width="8" stroke-linecap="round"/>`;
    const shorts = longShorts
      ? `<path d="M62,256 L238,256 L252,398 L162,398 L150,334 L138,398 L48,398 Z" fill="${J}"/><path d="M62,264 L238,264" stroke="${T}" stroke-width="3"/>
         <path d="M64,272 L52,394 M236,272 L248,394" stroke="${T}" stroke-width="5"/><path d="M48,392 L138,392 M162,392 L252,392" stroke="${T}" stroke-width="4"/>`
      : `<path d="M66,256 L234,256 L248,350 L160,350 L150,316 L140,350 L52,350 Z" fill="${J}"/><path d="M66,264 L234,264" stroke="${T}" stroke-width="3"/>
         <path d="M70,272 L58,346 M230,272 L242,346" stroke="${T}" stroke-width="5"/><path d="M52,344 L140,344 M160,344 L248,344" stroke="${T}" stroke-width="4"/>`;
    const pockets = o.pockets === "with"
      ? `<path d="M84,276 Q80,300 92,318 M216,276 Q220,300 208,318" fill="none" stroke="${T}" stroke-width="2.5" stroke-dasharray="4 3"/>` : "";
    const outline = c.id === "C" ? ' stroke="#9aa6b8" stroke-width="1.2"' : "";
    return `<svg viewBox="0 0 300 420" xmlns="http://www.w3.org/2000/svg" aria-label="Jersey preview">
      <g opacity="${upOp}"${outline}>${sleeved ? tee : tank}
        <rect x="141" y="44" width="6" height="14" fill="${T}" stroke="none"/><rect x="153" y="44" width="6" height="14" fill="${T}" stroke="none"/>
        <text x="150" y="96" text-anchor="middle" font-family="Oswald, Impact, sans-serif" font-weight="600" font-size="26" fill="${X}" stroke="none" letter-spacing="1.5"${fit}>${esc(name)}</text>
        <text x="150" y="196" text-anchor="middle" font-family="Oswald, Impact, sans-serif" font-weight="700" font-size="94" fill="${X}" stroke="none">${esc(num)}</text></g>
      <g opacity="${shOp}"${outline}>${shorts}${pockets}</g></svg>`;
  }

  // Small jersey icon for the cluster picker
  function jerseyIcon(id) {
    const c = byId(id);
    const st = c.id === "C" ? ' stroke="#9aa6b8" stroke-width="2"' : "";
    return `<svg viewBox="0 0 120 120" aria-hidden="true"><path d="M40,14 Q60,24 80,14 L104,26 L116,52 L100,60 L94,50 L94,110 L26,110 L26,50 L20,60 L4,52 L16,26 Z" fill="${c.jersey}"${st}/>
      <path d="M40,14 Q60,24 80,14" fill="none" stroke="${c.trim}" stroke-width="5"/><text x="60" y="84" text-anchor="middle" font-family="Oswald, Impact, sans-serif" font-weight="700" font-size="34" fill="${c.text}">${c.id}</text></svg>`;
  }

  // Four-colour shield used as the District logo
  const LOGO = `<svg viewBox="0 0 64 72" aria-hidden="true"><defs><clipPath id="djShield"><path d="M32 2 L60 12 V36 C60 54 47 65 32 70 C17 65 4 54 4 36 V12 Z"/></clipPath></defs>
    <g clip-path="url(#djShield)"><rect x="0" y="0" width="32" height="36" fill="#2F6BFF"/><rect x="32" y="0" width="32" height="36" fill="#22B26A"/>
    <rect x="0" y="36" width="32" height="36" fill="#E9EEF5"/><rect x="32" y="36" width="32" height="36" fill="#E5323B"/></g>
    <path d="M32 2 L60 12 V36 C60 54 47 65 32 70 C17 65 4 54 4 36 V12 Z" fill="none" stroke="#FFD60A" stroke-width="3"/>
    <text x="32" y="44" text-anchor="middle" font-family="Oswald, Impact, sans-serif" font-weight="700" font-size="20" fill="#0c1018" stroke="#fff" stroke-width="3" paint-order="stroke">DJ</text></svg>`;

  return { CLUSTERS, byId, STYLES, STYLE_KEYS, ITEMS, SLEEVE, POCKET, SIZES, PRICE_LABEL, PRICE_KEYS, DEFAULT_PRICES, defaultSleeve,
    API_URL, esc, priceKey, price, aed, fmtDeadline, theme, load, design, post, errText, readFile, jerseySvg, jerseyIcon, LOGO };
})();
