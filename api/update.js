const APPS_SCRIPT_URL = "https://script.google.com/macros/s/AKfycbxK9lZz6zKLabBjv_qcE_iJuRbtJc9agKOICq-vB8BrNLGsoTjpJA7LPSeFHuHTGelflQ/exec";

export default async function handler(request, response) {
  response.setHeader("Access-Control-Allow-Origin", "*");
  response.setHeader("Access-Control-Allow-Methods", "GET,POST,OPTIONS");
  response.setHeader("Access-Control-Allow-Headers", "Content-Type");

  if (request.method === "OPTIONS") {
    return response.status(204).end();
  }

  let habitName;
  let date;
  let completed;

  if (request.method === "POST") {
    habitName = request.body?.habitName;
    date = request.body?.date;
    completed = request.body?.completed;
  } else {
    habitName = request.query?.habitName;
    date = request.query?.date;
    completed = request.query?.completed;
  }

  if (!habitName || !date) {
    return response.status(400).json({ ok: false, error: "Habit atau tanggal tidak valid" });
  }

  const params = new URLSearchParams({
    habitName: String(habitName),
    date: String(date),
    completed: String(completed === true || completed === "true")
  });

  try {
    const upstream = await fetch(`${APPS_SCRIPT_URL}?${params.toString()}`, { cache: "no-store" });
    const text = await upstream.text();

    let result;
    try {
      result = JSON.parse(text);
    } catch (_) {
      return response.status(upstream.status).json({ ok: false, error: "Apps Script belum mengembalikan JSON" });
    }

    return response.status(upstream.status).json(result);
  } catch (error) {
    return response.status(502).json({ ok: false, error: String(error.message || error) });
  }
}
