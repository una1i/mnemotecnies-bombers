// Desa i llegeix les dades de les mnemotècnies a Netlify Blobs.
// GET  /api/dades  -> retorna el JSON desat (o 404 si encara no n'hi ha)
// PUT  /api/dades  -> desa el JSON (sense clau).
import { getStore } from "@netlify/blobs";

export default async (req) => {
  const store = getStore("mnemotecnies");
  if (req.method === "GET") {
    const data = await store.get("dades", { type: "json" });
    if (!data) return new Response("{}", { status: 404, headers: { "content-type": "application/json" } });
    return Response.json(data, { headers: { "cache-control": "no-store" } });
  }
  if (req.method === "PUT") {
    let data;
    try { data = await req.json(); } catch { return new Response("JSON no vàlid", { status: 400 }); }
    if (!data || !Array.isArray(data.temes)) return new Response("Format no vàlid", { status: 400 });
    const anterior = await store.get("dades", { type: "json" });
    if (anterior) await store.setJSON("dades-anterior", anterior);
    await store.setJSON("dades", data);
    return Response.json({ ok: true, desat: new Date().toISOString() });
  }
  return new Response("Mètode no permès", { status: 405 });
};

export const config = { path: "/api/dades" };
