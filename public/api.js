async function apiRequest(action, payload = {}) {
  const response = await fetch(`/api/${encodeURIComponent(action)}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload)
  });

  let result;
  try {
    result = await response.json();
  } catch {
    throw new Error(`服务器返回无效响应（HTTP ${response.status}）`);
  }

  if (!response.ok) {
    throw new Error(result.message || `请求失败（HTTP ${response.status}）`);
  }
  return result;
}
