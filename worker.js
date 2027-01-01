// Penghubung Rivora Smart Office -> Cloudflare Workers AI.
// Dipasang di Cloudflare: Workers & Pages > Create Worker > Edit code > tempel > Deploy.
// Token tidak disimpan di sini; token dikirim aplikasi pada setiap permintaan.

// Ganti "*" dengan alamat web Anda (mis. "https://nama.edgeone.app") agar hanya web Anda yang bisa memakai.
const ALLOWED_ORIGIN = "*";

export default {
  async fetch(request) {
    const cors = {
      "Access-Control-Allow-Origin": ALLOWED_ORIGIN,
      "Access-Control-Allow-Methods": "POST, OPTIONS",
      "Access-Control-Allow-Headers": "Authorization, Content-Type",
    };
    const fail = (status, message) =>
      Response.json({ success: false, errors: [{ message }] }, { status, headers: cors });

    if (request.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
    if (request.method !== "POST") return fail(405, "Gunakan POST");
    if (ALLOWED_ORIGIN !== "*" && request.headers.get("Origin") !== ALLOWED_ORIGIN) return fail(403, "Origin ditolak");

    const body = await request.json().catch(() => null);
    const { accountId, model, prompt } = body || {};
    if (!/^[a-f0-9]{32}$/i.test(accountId || "")) return fail(400, "Account ID tidak valid");
    if (!/^@cf\/[\w-]+\/[\w.-]+$/.test(model || "")) return fail(400, "Model tidak valid");
    if (!prompt) return fail(400, "Prompt kosong");

    const res = await fetch(`https://api.cloudflare.com/client/v4/accounts/${accountId}/ai/run/${model}`, {
      method: "POST",
      headers: { Authorization: request.headers.get("Authorization") || "", "Content-Type": "application/json" },
      body: JSON.stringify({ prompt: String(prompt).slice(0, 2000) }),
    });
    return new Response(res.body, {
      status: res.status,
      headers: { ...cors, "Content-Type": res.headers.get("Content-Type") || "application/json" },
    });
  },
};
