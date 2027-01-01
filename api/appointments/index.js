module.exports = async function (context, req) {
  const data = req.body;

  if (!data || !data.customerName || !data.phone) {
    context.res = {
      status: 400,
      body: { error: "Faltan datos obligatorios (nombre o teléfono)." }
    };
    return;
  }

  context.log("Nueva cita recibida:", JSON.stringify(data));

  context.res = {
    status: 200,
    headers: { "Content-Type": "application/json" },
    body: { ok: true, referenceId: data.referenceId || "OK" }
  };
};
