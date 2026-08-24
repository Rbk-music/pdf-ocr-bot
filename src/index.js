import * as XLSX from "xlsx";

export default {
  async fetch(request, env) {
    if (request.method !== "POST") {
      return new Response("Bot is active!");
    }

    try {
      const update = await request.json();
      const message = update.message;

      if (message && message.document) {
        const chatId = message.chat.id;
        const fileId = message.document.file_id;

        await sendMessage(env, chatId, "⏳ فایل PDF اسکن‌شده دریافت شد. در حال پردازش دقیق...");

        const result = await processPdfWithGemini(env, fileId);

        if (result.success && result.markdownTable) {
          const rows = markdownToRows(result.markdownTable);

          if (rows.length === 0) {
            await sendMessage(env, chatId, "❌ جدولی در متن استخراج‌شده پیدا نشد.");
          } else {
            const xlsxBuffer = rowsToXlsxBuffer(rows);
            await sendDocument(env, chatId, xlsxBuffer, "Courses_List.xlsx");
          }
        } else {
          await sendMessage(env, chatId, `❌ خطا: ${result.error}`);
        }
      }

      return new Response("OK");
    } catch (e) {
      return new Response("Error: " + e.message);
    }
  },
};

async function sendMessage(env, chatId, text) {
  await fetch(`https://api.telegram.org/bot${env.TELEGRAM_TOKEN}/sendMessage`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ chat_id: chatId, text }),
  });
}

function arrayBufferToBase64(buffer) {
  let binary = "";
  const bytes = new Uint8Array(buffer);
  const chunkSize = 8192;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode.apply(null, chunk);
  }
  return btoa(binary);
}

async function processPdfWithGemini(env, fileId) {
  try {
    const fileRes = await fetch(
      `https://api.telegram.org/bot${env.TELEGRAM_TOKEN}/getFile?file_id=${fileId}`
    );
    const fileData = await fileRes.json();

    if (!fileData.ok) return { success: false, error: "فایل از تلگرام دریافت نشد." };

    const filePath = fileData.result.file_path;
    const pdfUrl = `https://api.telegram.org/file/bot${env.TELEGRAM_TOKEN}/${filePath}`;

    const pdfBuffer = await (await fetch(pdfUrl)).arrayBuffer();
    const base64Pdf = arrayBufferToBase64(pdfBuffer);

    const prompt = `
    This PDF contains scanned images of tables.
    Perform OCR and convert all visible table data into a single Markdown table.
    Keep every column exactly as it appears; do not merge or drop columns.
    Convert all Persian/Arabic digits to English digits.
    If the PDF has multiple pages with the same table structure, merge all rows into ONE table using the header only once.
    Output ONLY the raw markdown table, no extra explanations.
    `;

    const geminiRes = await fetch(
      `https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=${env.GEMINI_API_KEY}`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          contents: [
            {
              parts: [
                { text: prompt },
                {
                  inline_data: {
                    mime_type: "application/pdf",
                    data: base64Pdf,
                  },
                },
              ],
            },
          ],
        }),
      }
    );

    const result = await geminiRes.json();

    if (result.error) {
      return { success: false, error: result.error.message };
    }

    let text = result.candidates?.[0]?.content?.parts?.[0]?.text || null;
    if (text) {
      text = text.replace(/```markdown/g, "").replace(/```/g, "").trim();
      return { success: true, markdownTable: text };
    }

    return { success: false, error: "هیچ متنی استخراج نشد." };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

function markdownToRows(markdown) {
  const lines = markdown.trim().split("\n");
  const rows = [];

  for (const line of lines) {
    const trimmed = line.trim();
    if (!trimmed.startsWith("|")) continue;
    if (/^\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?$/.test(trimmed)) continue;

    const cells = trimmed
      .split("|")
      .slice(1, -1)
      .map((c) => c.trim());

    rows.push(cells);
  }

  return rows;
}

function rowsToXlsxBuffer(rows) {
  const worksheet = XLSX.utils.aoa_to_sheet(rows);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Courses");
  return XLSX.write(workbook, { type: "buffer", bookType: "xlsx" });
}

async function sendDocument(env, chatId, xlsxBuffer, filename) {
  const formData = new FormData();
  const blob = new Blob([xlsxBuffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });

  formData.append("chat_id", chatId);
  formData.append("document", blob, filename);

  await fetch(`https://api.telegram.org/bot${env.TELEGRAM_TOKEN}/sendDocument`, {
    method: "POST",
    body: formData,
  });
}
