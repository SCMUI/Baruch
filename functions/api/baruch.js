export async function onRequest(context) {
  const url = new URL(context.request.url);
  const endpoint = context.env.BARUCH_APPS_SCRIPT_URL;
  if (!endpoint) return Response.json({ ok: false, error: 'The SCM UI Apps Script endpoint has not been configured yet.' }, { status: 503 });
  try {
    let response;
    if (context.request.method === 'GET' && url.searchParams.get('action') === 'config') {
      response = await fetch(`${endpoint}?action=config`);
    } else if (context.request.method === 'POST') {
      response = await fetch(endpoint, { method: 'POST', headers: { 'content-type': 'application/json' }, body: await context.request.text(), redirect: 'follow' });
    } else {
      return Response.json({ ok: false, error: 'Unsupported API request.' }, { status: 405 });
    }
    const payload = await response.text();
    return new Response(payload, { status: response.ok ? 200 : response.status, headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' } });
  } catch (error) {
    return Response.json({ ok: false, error: 'Could not reach the SCM UI reporting service.' }, { status: 502 });
  }
}
