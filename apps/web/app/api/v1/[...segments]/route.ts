import { NextRequest } from "next/server";

type Context = { params: Promise<{ segments: string[] }> };
const forwarded = ["cookie", "content-type", "content-length", "range", "if-range"];
const returned = ["content-type", "content-length", "content-range", "accept-ranges",
  "content-disposition", "set-cookie", "x-content-type-options"];

async function proxy(request: NextRequest, context: Context) {
  const { segments } = await context.params;
  if (request.method !== "GET" && request.headers.get("sec-fetch-site") === "cross-site") {
    return Response.json({ detail: "Origem da solicitação inválida." }, { status: 403 });
  }
  const headers = new Headers();
  for (const name of forwarded) {
    const value = request.headers.get(name);
    if (value) headers.set(name, value);
  }
  const origin = process.env.ENGINE_ORIGIN || "http://127.0.0.1:8000";
  const url = `${origin}/api/v1/${segments.map(encodeURIComponent).join("/")}`;
  try {
    const upstream = await fetch(url, {
      method: request.method,
      headers,
      ...(request.body ? { body: request.body, duplex: "half" } : {}),
      cache: "no-store",
      redirect: "manual",
    });
    const output = new Headers({ "cache-control": "private, no-store" });
    for (const name of returned) {
      const value = upstream.headers.get(name);
      if (value) output.set(name, value);
    }
    return new Response(upstream.body, { status: upstream.status, headers: output });
  } catch {
    return Response.json({ detail: "O motor de normalização está indisponível." }, { status: 502 });
  }
}

export { proxy as GET, proxy as POST, proxy as DELETE };
