// Vercel serverless function: reads one chunk of a raw spreadsheet using Claude
// and returns clean, structured student mark records. Runs only on the server,
// so your API key is never exposed to visitors.

export default async function handler(req, res) {
  if (req.method !== "POST") {
    return res.status(405).json({ error: "Method not allowed" });
  }

  const { sheetName, rows } = req.body || {};
  if (!rows || !Array.isArray(rows)) {
    return res.status(400).json({ error: "Missing 'rows' in request body" });
  }

  const apiKey = process.env.ANTHROPIC_API_KEY;
  if (!apiKey) {
    return res.status(500).json({ error: "Server is missing ANTHROPIC_API_KEY. Add it in Vercel > Settings > Environment Variables." });
  }

  const prompt = `You are given the raw contents of a portion of one worksheet from a school marks/tabulation spreadsheet. Sheet name: "${sheetName}".

Raw rows (array of arrays, top rows may be titles/teacher names/merged headers; later rows are student data; absent/not-applicable marks may appear as "AB", "NA", or blank):
${JSON.stringify(rows)}

Task: extract every individual student mark you can find and return ONLY a JSON array (no markdown, no code fences, no explanation before or after) in exactly this shape:
[{"studentId": string, "studentName": string, "class": string, "section": string, "subject": string, "test": string, "maxMarks": number, "marksObtained": number}]

Rules:
- If a subject has both sub-component columns (e.g. Physics/Chemistry/Biology feeding into a combined "Science" total) and a combined total column, use only the combined total column and skip the sub-components.
- Skip any cell that is "AB", "NA", blank, or not a real number.
- If duplicate/typo'd column labels make the test number ambiguous, infer the test order (Test 1, Test 2, ...) from left-to-right column order.
- Normalize subject names to their common full name (e.g. "Eng" -> "English", "Maths" -> "Mathematics", "Sci" -> "Science", "So Sci" -> "Social Science", "Hin" -> "Hindi").
- If this chunk contains header/context rows only and no actual student rows, or if it's a summary/analysis sheet with no individual student marks, return an empty array [].
- Never invent data not present in the rows.`;

  try {
    const response = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-api-key": apiKey,
        "anthropic-version": "2023-06-01",
      },
      body: JSON.stringify({
        model: "claude-sonnet-5",
        max_tokens: 8000,
        messages: [{ role: "user", content: prompt }],
      }),
    });

    const data = await response.json();
    if (!response.ok) {
      return res.status(502).json({ error: data?.error?.message || "Anthropic API error" });
    }

    const text = (data.content || []).map((b) => b.text || "").join("");
    const cleaned = text.replace(/```json|```/g, "").trim();

    let records;
    try {
      records = JSON.parse(cleaned);
    } catch (e) {
      return res.status(502).json({ error: "Could not parse AI response as JSON", raw: text.slice(0, 800) });
    }
    if (!Array.isArray(records)) records = [];

    return res.status(200).json({ records });
  } catch (err) {
    return res.status(500).json({ error: String(err) });
  }
}
