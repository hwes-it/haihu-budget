// AI 報價單辨識（登入學校帳號、允許名單內才能用）
const AIParse = (() => {
  const SUPABASE_URL = "https://lhvpaboydytfuummmnob.supabase.co";
  const SUPABASE_ANON_KEY = "sb_publishable_JvYafVHS9WXZ2itjtytn4A_I7YOn13X";
  let client = null;
  function sb() {
    if (!client && window.supabase) client = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);
    return client;
  }
  async function session() {
    const c = sb(); if (!c) return null;
    const { data } = await c.auth.getSession();
    return data.session;
  }
  async function login() {
    const c = sb(); if (!c) throw new Error("登入元件載入失敗");
    await c.auth.signInWithOAuth({ provider: "google", options: { redirectTo: location.href.split("#")[0], queryParams: { hd: "mail.hwes.tyc.edu.tw" } } });
  }
  async function parse(file) {
    const s = await session();
    if (!s) return null;
    const buf = await file.arrayBuffer();
    let binary = ""; const bytes = new Uint8Array(buf);
    for (let i = 0; i < bytes.length; i += 32768) binary += String.fromCharCode.apply(null, bytes.subarray(i, i + 32768));
    const resp = await fetch(`${SUPABASE_URL}/functions/v1/parse-quote`, {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: `Bearer ${s.access_token}`, apikey: SUPABASE_ANON_KEY },
      body: JSON.stringify({ pdfBase64: btoa(binary) }),
    });
    const json = await resp.json().catch(() => ({}));
    if (!resp.ok) throw new Error(json.error || "AI 辨識失敗");
    return json;
  }
  return { session, login, parse };
})();
