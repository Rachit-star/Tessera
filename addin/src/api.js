export async function checkBackendHealth() {
  const res = await fetch("/api/health");
  if (!res.ok) throw new Error(`Backend error: ${res.status}`);
  return res.json();
}

export async function sendSelectionToBackend(payload) {
  const res = await fetch("/api/workbook/inspect-selection", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(`Backend error: ${res.status}`);
  return res.json();
}

export async function profileWorkbook(snapshot) {
  const res = await fetch("/api/workbook/profile", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(snapshot),
  });
  if (!res.ok) throw new Error(`Backend error: ${res.status}`);
  return res.json();
}