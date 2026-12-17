const ALLOWED_ACTIONS = new Set([
  'requestSessionLockAndSerial',
  'releaseSessionLock',
  'processMultipleTrackingNumbers',
  'getSheetData'
]);

export async function onRequestPost({ request, env, params }) {
  const action = params.action;
  if (!ALLOWED_ACTIONS.has(action)) {
    return Response.json({ success: false, message: '未知的 API 操作。' }, { status: 404 });
  }

  if (!env.APPS_SCRIPT_URL || !env.APPS_SCRIPT_API_KEY) {
    return Response.json(
      { success: false, message: '服务端尚未配置 Apps Script API。' },
      { status: 500 }
    );
  }

  let payload;
  try {
    payload = await request.json();
  } catch {
    return Response.json({ success: false, message: '请求内容不是有效的 JSON。' }, { status: 400 });
  }

  try {
    const upstream = await fetch(env.APPS_SCRIPT_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ...payload, action, apiKey: env.APPS_SCRIPT_API_KEY })
    });

    const result = await upstream.json();
    return Response.json(result, { status: upstream.ok ? 200 : 502 });
  } catch (error) {
    console.error('Apps Script API request failed:', error);
    return Response.json(
      { success: false, message: '无法连接 Apps Script 服务，请稍后重试。' },
      { status: 502 }
    );
  }
}
