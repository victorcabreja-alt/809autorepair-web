const https = require("https");
const { URL } = require("url");

const GRAPH_SCOPE = "https://graph.microsoft.com/.default";

function httpsRequest(urlString, options = {}, body = null) {
  return new Promise((resolve, reject) => {
    const parsedUrl = new URL(urlString);
    const headers = { ...(options.headers || {}) };
    let payload = null;

    if (body !== null && body !== undefined) {
      payload = Buffer.isBuffer(body) ? body : Buffer.from(body, "utf8");
      headers["Content-Length"] = payload.length;
    }

    const req = https.request(
      {
        hostname: parsedUrl.hostname,
        path: parsedUrl.pathname + parsedUrl.search,
        method: options.method || "GET",
        headers,
        timeout: 15000
      },
      (res) => {
        const chunks = [];
        res.on("data", (chunk) => chunks.push(chunk));
        res.on("end", () => {
          const text = Buffer.concat(chunks).toString("utf8");
          if (res.statusCode >= 200 && res.statusCode < 300) {
            resolve({ status: res.statusCode, text });
          } else {
            reject(new Error(`HTTP ${res.statusCode}: ${text.slice(0, 500)}`));
          }
        });
      }
    );

    req.on("timeout", () => {
      req.destroy(new Error("Request timeout (15s)"));
    });
    req.on("error", reject);

    if (payload) req.write(payload);
    req.end();
  });
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function cleanStr(value, maxLen = 255) {
  if (value === null || value === undefined) return "";
  return String(value).trim().slice(0, maxLen);
}

async function getAccessToken(tenantId, clientId, clientSecret) {
  const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;
  const form = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    scope: GRAPH_SCOPE,
    grant_type: "client_credentials"
  }).toString();

  const res = await httpsRequest(
    tokenUrl,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" }
    },
    form
  );

  const json = JSON.parse(res.text);
  if (!json.access_token) {
    throw new Error("No access_token returned by Entra ID");
  }
  return json.access_token;
}

async function resolveSiteId(token, hostname, sitePath) {
  const normalizedPath = sitePath.startsWith("/") ? sitePath : `/${sitePath}`;
  const url = `https://graph.microsoft.com/v1.0/sites/${hostname}:${normalizedPath.replace(/\/$/, "")}`;
  const res = await httpsRequest(url, {
    method: "GET",
    headers: { Authorization: `Bearer ${token}` }
  });
  const json = JSON.parse(res.text);
  if (!json.id) {
    throw new Error("Unable to resolve SharePoint site ID");
  }
  return json.id;
}

async function createListItem(token, siteId, listName, fields) {
  const url = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${encodeURIComponent(listName)}/items`;
  const res = await httpsRequest(
    url,
    {
      method: "POST",
      headers: {
        Authorization: `Bearer ${token}`,
        "Content-Type": "application/json"
      }
    },
    JSON.stringify({ fields })
  );
  return JSON.parse(res.text);
}

async function sendNotificationEmail(token, mailFrom, mailTo, data, refId) {
  const vehicle = [data.year, data.make, data.model, data.trim].filter(Boolean).join(" ") || "No especificado";
  const rows = [
    ["Referencia", refId],
    ["Cliente", data.customerName],
    ["Teléfono", data.phone],
    ["Vehículo", vehicle],
    ["VIN", data.vin || "—"],
    ["Motor", data.engine || "—"],
    ["Combustible / Tracción", [data.fuelType, data.driveType].filter(Boolean).join(" / ") || "—"],
    ["Carrocería", data.bodyClass || "—"],
    ["Fecha solicitada", data.preferredDate || "—"],
    ["Hora solicitada", data.preferredTime || "—"],
    ["Síntomas / Servicio", data.issueDescription || "—"],
    ["Consentimiento SMS", data.smsConsent ? "Sí" : "No"]
  ];

  const htmlRows = rows
    .map(
      ([label, val]) =>
        `<tr><th style="text-align:left;padding:8px 12px;background:#f8fafc;border:1px solid #e2e8f0;color:#475569;width:36%;">${escapeHtml(label)}</th>` +
        `<td style="padding:8px 12px;border:1px solid #e2e8f0;color:#0f172a;">${escapeHtml(val)}</td></tr>`
    )
    .join("");

  const htmlBody = `
    <div style="font-family:Arial,sans-serif;max-width:620px;margin:0 auto;">
      <div style="background:#0b192c;color:#ffffff;padding:16px 20px;border-left:5px solid #1d74d8;">
        <h2 style="margin:0;font-size:18px;">New Appointment — 809 Auto Repair LLC</h2>
        <p style="margin:4px 0 0;font-size:13px;color:#cbd5e1;">Referencia: <strong>${escapeHtml(refId)}</strong></p>
      </div>
      <table style="border-collapse:collapse;width:100%;font-size:14px;margin-top:12px;">
        ${htmlRows}
      </table>
    </div>
  `;

  const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(mailFrom)}/sendMail`;
  const payload = {
    message: {
      subject: `New Appointment [${refId}] - ${data.customerName} (${vehicle})`,
      body: { contentType: "HTML", content: htmlBody },
      toRecipients: [{ emailAddress: { address: mailTo } }]
    },
    saveToSentItems: true
  };

  await httpsRequest(
    url,
    {
      method: "POST",
      headers: {
        Authorization: `Bearer ${token}`,
        "Content-Type": "application/json"
      }
    },
    JSON.stringify(payload)
  );
}

module.exports = async function (context, req) {
  let data = req.body;
  if (typeof data === "string") {
    try {
      data = JSON.parse(data);
    } catch (_) {
      context.res = {
        status: 400,
        headers: { "Content-Type": "application/json" },
        body: { error: "JSON inválido en el cuerpo de la solicitud." }
      };
      return;
    }
  }

  if (!data || !cleanStr(data.customerName) || !cleanStr(data.phone)) {
    context.res = {
      status: 400,
      headers: { "Content-Type": "application/json" },
      body: { error: "Faltan datos obligatorios (customerName o phone)." }
    };
    return;
  }

  const refId = cleanStr(data.referenceId, 64) || `APT-${Date.now()}`;
  const yearNum = parseInt(cleanStr(data.year, 10), 10);

  const normalized = {
    referenceId: refId,
    customerName: cleanStr(data.customerName, 150),
    phone: cleanStr(data.phone, 50),
    vin: cleanStr(data.vin, 17).toUpperCase(),
    year: Number.isInteger(yearNum) && yearNum >= 1900 && yearNum <= 2099 ? String(yearNum) : "",
    make: cleanStr(data.make, 80),
    model: cleanStr(data.model, 80),
    trim: cleanStr(data.trim, 80),
    engine: cleanStr(data.engine, 120),
    fuelType: cleanStr(data.fuelType, 60),
    driveType: cleanStr(data.driveType, 60),
    bodyClass: cleanStr(data.bodyClass, 100),
    preferredDate: cleanStr(data.preferredDate, 20),
    preferredTime: cleanStr(data.preferredTime, 40),
    issueDescription: cleanStr(data.issueDescription, 2000),
    smsConsent: Boolean(data.smsConsent)
  };

  const tenantId = process.env.TENANT_ID;
  const clientId = process.env.CLIENT_ID;
  const clientSecret = process.env.CLIENT_SECRET;
  const spHostname = process.env.SP_HOSTNAME || "brotherscarsalescom-my.sharepoint.com";
  const spSitePath = process.env.SP_SITE_PATH || "/personal/victor_809autorepair_com1";
  const spListName = process.env.SP_LIST_NAME || "809_Auto_Repair_Appointments";
  const mailFrom = process.env.MAIL_FROM || "victor@809autorepair.com";
  const mailTo = process.env.MAIL_TO || "appointments@809autorepair.com";

  if (!tenantId || !clientId || !clientSecret) {
    context.log.error("Faltan variables de entorno TENANT_ID, CLIENT_ID o CLIENT_SECRET.");
    context.res = {
      status: 500,
      headers: { "Content-Type": "application/json" },
      body: { error: "API sin credenciales de Microsoft Entra ID configuradas." }
    };
    return;
  }

  const fields = {
    Title: normalized.referenceId,
    SubmittedAt: new Date().toISOString(),
    CustomerName: normalized.customerName,
    Phone: normalized.phone,
    VIN: normalized.vin,
    Make: normalized.make,
    Model: normalized.model,
    Trim: normalized.trim,
    Engine: normalized.engine,
    FuelType: normalized.fuelType,
    DriveType: normalized.driveType,
    BodyClass: normalized.bodyClass,
    PreferredTime: normalized.preferredTime,
    IssueDescription: normalized.issueDescription,
    SMSConsent: normalized.smsConsent,
    Status: "Pending"
  };

  if (normalized.year) {
    fields.Year = parseInt(normalized.year, 10);
  }
  if (/^\d{4}-\d{2}-\d{2}$/.test(normalized.preferredDate)) {
    fields.PreferredDate = `${normalized.preferredDate}T12:00:00Z`;
  }

  let savedToList = false;
  let emailSent = false;
  let token;

  try {
    token = await getAccessToken(tenantId, clientId, clientSecret);
  } catch (err) {
    context.log.error("Error obteniendo token OAuth:", err.message);
    context.res = {
      status: 502,
      headers: { "Content-Type": "application/json" },
      body: { error: "Error de autenticación con Microsoft Graph." }
    };
    return;
  }

  try {
    const siteId = await resolveSiteId(token, spHostname, spSitePath);
    await createListItem(token, siteId, spListName, fields);
    savedToList = true;
  } catch (err) {
    context.log.error("Error guardando en SharePoint List:", err.message);
  }

  try {
    await sendNotificationEmail(token, mailFrom, mailTo, normalized, refId);
    emailSent = true;
  } catch (err) {
    context.log.error("Error enviando correo vía Graph:", err.message);
  }

  if (!savedToList && !emailSent) {
    context.res = {
      status: 502,
      headers: { "Content-Type": "application/json" },
      body: { error: "No se pudo guardar la cita ni enviar el correo.", savedToList, emailSent }
    };
    return;
  }

  context.res = {
    status: 200,
    headers: { "Content-Type": "application/json" },
    body: {
      ok: true,
      referenceId: refId,
      savedToList,
      emailSent
    }
  };
};
