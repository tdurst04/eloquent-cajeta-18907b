const { google } = require("googleapis");

const ITEMS_SHEET = "Items";
const TX_SHEET = "Transactions";

function getAuth() {
  const clientEmail = process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL;
  const privateKey = (process.env.GOOGLE_PRIVATE_KEY || "").replace(/\\n/g, "\n");
  if (!clientEmail || !privateKey) {
    throw new Error("Missing GOOGLE_SERVICE_ACCOUNT_EMAIL or GOOGLE_PRIVATE_KEY");
  }
  return new google.auth.JWT({
    email: clientEmail,
    key: privateKey,
    scopes: ["https://www.googleapis.com/auth/spreadsheets"],
  });
}

async function getSheets() {
  const auth = getAuth();
  await auth.authorize();
  return google.sheets({ version: "v4", auth });
}

function json(statusCode, payload) {
  return {
    statusCode,
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  };
}

function nowIso() {
  return new Date().toISOString();
}

exports.handler = async (event) => {
  try {
    const spreadsheetId = process.env.GOOGLE_SHEET_ID;
    if (!spreadsheetId) throw new Error("Missing GOOGLE_SHEET_ID");

    const sheets = await getSheets();

    // Lookup by QR
    if (event.httpMethod === "GET") {
      const qr = (event.queryStringParameters?.qr || "").trim();
      if (!qr) return json(400, { ok: false, error: "Missing qr parameter" });

      const itemsResp = await sheets.spreadsheets.values.get({
        spreadsheetId,
        range: `${ITEMS_SHEET}!A2:N`,
      });

      const rows = itemsResp.data.values || [];
      const match = rows.find((row) => (row[1] || "").trim() === qr);
      if (!match) return json(404, { ok: false, error: `QR code not found: ${qr}` });

      return json(200, {
        ok: true,
        item: {
          itemId: match[0] || "",
          qrCode: match[1] || "",
          itemName: match[2] || "",
          category: match[3] || "",
          unit: match[4] || "",
          startingQty: Number(match[5] || 0),
          currentQty: Number(match[6] || 0),
          reorderPoint: Number(match[7] || 0),
          status: match[8] || "",
          lastScan: match[9] || "",
          lastPO: match[10] || "",
          location: match[11] || "",
          notes: match[12] || "",
          scanCount: Number(match[13] || 0),
        },
      });
    }

    if (event.httpMethod !== "POST") {
      return json(405, { ok: false, error: "Method not allowed" });
    }

    const body = JSON.parse(event.body || "{}");
    const qrCode = String(body.qrCode || "").trim();
    const action = String(body.action || "").trim().toUpperCase();
    const quantity = Number(body.quantity || 0);
    const purchaseOrder = String(body.purchaseOrder || "").trim();
    const requestedBy = String(body.requestedBy || "").trim();
    const notes = String(body.notes || "").trim();
    const source = String(body.source || "Netlify Mobile App").trim();

    if (!qrCode) throw new Error("qrCode is required");
    if (!["IN", "OUT"].includes(action)) throw new Error("action must be IN or OUT");
    if (!quantity || quantity < 1) throw new Error("quantity must be at least 1");
    if (!purchaseOrder) throw new Error("purchaseOrder is required");

    const itemsResp = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range: `${ITEMS_SHEET}!A2:N`,
      valueRenderOption: "UNFORMATTED_VALUE",
    });

    const rows = itemsResp.data.values || [];
    const rowIndex = rows.findIndex((row) => String(row[1] || "").trim() === qrCode);
    if (rowIndex === -1) throw new Error(`QR code not found: ${qrCode}`);

    const rowNumber = rowIndex + 2;
    const row = rows[rowIndex];

    const itemId = row[0] || "";
    const itemName = row[2] || "";
    const previousQty = Number(row[6] || 0);
    const reorderPoint = Number(row[7] || 0);
    const scanCount = Number(row[13] || 0);

    const newQty = action === "OUT" ? previousQty - quantity : previousQty + quantity;
    if (newQty < 0) throw new Error(`Not enough inventory. Current qty: ${previousQty}`);

    const status = newQty <= reorderPoint ? "LOW" : "OK";
    const timestamp = nowIso();
    const transactionId = `TXN-${Date.now()}`;

    // Append full transaction log
    await sheets.spreadsheets.values.append({
      spreadsheetId,
      range: `${TX_SHEET}!A:M`,
      valueInputOption: "USER_ENTERED",
      insertDataOption: "INSERT_ROWS",
      requestBody: {
        values: [[
          timestamp,
          transactionId,
          qrCode,
          itemId,
          itemName,
          action,
          quantity,
          purchaseOrder,
          requestedBy,
          previousQty,
          newQty,
          notes,
          source
        ]],
      },
    });

    // Update non-formula metadata on the Items sheet
    await sheets.spreadsheets.values.batchUpdate({
      spreadsheetId,
      requestBody: {
        valueInputOption: "USER_ENTERED",
        data: [
          { range: `${ITEMS_SHEET}!J${rowNumber}`, values: [[timestamp]] },     // Last Scan
          { range: `${ITEMS_SHEET}!K${rowNumber}`, values: [[purchaseOrder]] }, // Last PO
        ],
      },
    });

    return json(200, {
      ok: true,
      item: {
        itemId,
        itemName,
        qrCode,
        currentQty: newQty,
        reorderPoint,
        status,
        purchaseOrder,
        previousQty,
        lastScan: timestamp,
        scanCount: scanCount + 1,
      },
      transactionId,
    });
  } catch (error) {
    return json(500, { ok: false, error: error.message || "Unexpected error" });
  }
};
