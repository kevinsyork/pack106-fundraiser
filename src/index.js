const json = (data, status = 200) =>
  new Response(typeof data === "string" ? data : JSON.stringify(data), {
    status,
    headers: { "content-type": "application/json; charset=utf-8" },
  });

export default {
  async fetch(request, env) {
    const url = new URL(request.url);

    if (url.pathname === "/api/inventory" && request.method === "GET") {
      const upstream = await fetch(env.APPS_SCRIPT_URL + "?api=inventory");
      return json(await upstream.text(), upstream.ok ? 200 : 502);
    }

    if (url.pathname === "/api/order" && request.method === "POST") {
      // Master switch: set ORDERS_OPEN = "true" in wrangler.toml when a sale opens.
      if (env.ORDERS_OPEN !== "true") {
        return json(
          {
            success: false,
            error: "Orders are not open right now. Sign up at /notify to hear when they open.",
          },
          403
        );
      }

      const upstream = await fetch(env.APPS_SCRIPT_URL, {
        method: "POST",
        headers: { "content-type": "application/json; charset=utf-8" },
        body: await request.text(),
      });
      return json(await upstream.text(), upstream.ok ? 200 : 502);
    }

    // Sign up for (or unsubscribe from) sale announcements.
    if (url.pathname === "/api/notify" && request.method === "POST") {
      const body = await request.text();
      if (body.length > 5000) {
        return json({ success: false, error: "Request too large." }, 413);
      }

      const upstream = await fetch(env.APPS_SCRIPT_URL, {
        method: "POST",
        headers: { "content-type": "application/json; charset=utf-8" },
        body,
      });
      return json(await upstream.text(), upstream.ok ? 200 : 502);
    }

    return env.ASSETS.fetch(request);
  },
};
