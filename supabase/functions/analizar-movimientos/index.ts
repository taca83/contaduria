// supabase/functions/analizar-movimientos/index.ts
//
// Recibe una captura de pantalla con varios movimientos de una billetera/banco
// y usa OpenAI con visión para extraerlos como una lista estructurada.
//
// Reutiliza OPENAI_API_KEY, el mismo secret utilizado por analizar-recibo.

import { serve } from "https://deno.land/std@0.224.0/http/server.ts";

const OPENAI_API_KEY = Deno.env.get("OPENAI_API_KEY");

const CORS_HEADERS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
};

serve(async (req) => {
  if (req.method === "OPTIONS") {
    return new Response("ok", { headers: CORS_HEADERS });
  }

  if (!OPENAI_API_KEY) {
    console.error("⚠️ Falta el secret OPENAI_API_KEY.");
  }

  try {
    const rawBody = await req.text();

    if (!rawBody) {
      return new Response(JSON.stringify({ error: "Body vacío." }), {
        status: 400,
        headers: { ...CORS_HEADERS, "Content-Type": "application/json" },
      });
    }

    let body;
    try {
      body = JSON.parse(rawBody);
    } catch {
      console.error("Body no es JSON válido:", rawBody.slice(0, 200));
      return new Response(JSON.stringify({ error: "Body no es JSON válido." }), {
        status: 400,
        headers: { ...CORS_HEADERS, "Content-Type": "application/json" },
      });
    }

    const { image_base64, mime_type } = body;

    if (!image_base64) {
      return new Response(JSON.stringify({ error: "Falta la imagen (image_base64)." }), {
        status: 400,
        headers: { ...CORS_HEADERS, "Content-Type": "application/json" },
      });
    }

    if (!OPENAI_API_KEY) {
      return new Response(JSON.stringify({ error: "Falta configurar OPENAI_API_KEY en Supabase." }), {
        status: 500,
        headers: { ...CORS_HEADERS, "Content-Type": "application/json" },
      });
    }

    const dataUrl = `data:${mime_type || "image/jpeg"};base64,${image_base64}`;

    const systemPrompt = `Sos un asistente que lee capturas de pantalla de apps de billetera o banco (por ejemplo ARQ) que muestran una LISTA de varios movimientos juntos: transferencias enviadas, transferencias recibidas y cambios de divisa, por ejemplo USDc → ARS.

Por cada movimiento visible y legible devolvé un objeto con estos campos:

- "fecha": fecha en formato YYYY-MM-DD. Las capturas pueden mostrar fechas como "29 jul 2026" o movimientos agrupados bajo encabezados de fecha o mes. Inferí correctamente día, mes y año usando el contexto visible. Si realmente no hay forma de conocer el día pero sí el mes y el año, usá el día 1.
- "desc": descripción corta y clara del movimiento, por ejemplo "A Natalia Martina Wajsman", "De Hernan Pablo Israel" o "Cambio USDc a ARS".
- "tipo": solamente uno de estos valores: "gasto", "ingreso" o "cambio".
  - "gasto": plata que sale de la cuenta, normalmente marcada con signo negativo.
  - "ingreso": plata que entra a la cuenta, normalmente marcada con signo positivo.
  - "cambio": conversión entre monedas, por ejemplo USDc → ARS.
- "monto": número siempre positivo, sin símbolos de moneda ni separadores de miles. Usá punto como separador decimal cuando corresponda.
- "moneda": "ARS" o "USD", según la moneda del monto principal.
- "monto_destino": solamente para movimientos tipo "cambio" cuando sea posible identificar cuánto se recibió en la moneda destino. Debe ser un número positivo.
- "moneda_destino": solamente para movimientos tipo "cambio", por ejemplo "ARS".

Reglas importantes:

1. Extraé TODOS los movimientos legibles de la captura, no solamente el primero.
2. No inventes movimientos ni datos que no estén visibles.
3. Si un movimiento no puede leerse con suficiente confianza, omitilo.
4. Los montos deben devolverse como números JSON, no como strings.
5. USDc debe normalizarse como moneda "USD".
6. Para un cambio USD/USDc → ARS, "monto" representa el monto de origen en USD y "monto_destino" representa los ARS recibidos.
7. No confundas saldos, totales generales o encabezados con movimientos individuales.

Respondé SOLO con un objeto JSON válido con esta estructura exacta:

{
  "movimientos": [
    {
      "fecha": "YYYY-MM-DD",
      "desc": "Descripción",
      "tipo": "gasto",
      "monto": 1234.56,
      "moneda": "ARS"
    }
  ]
}

Si no encontrás movimientos legibles, respondé exactamente:
{"movimientos": []}`;

    const res = await fetch("https://api.openai.com/v1/chat/completions", {
      method: "POST",
      headers: {
        Authorization: `Bearer ${OPENAI_API_KEY}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        model: "gpt-4o-mini",
        response_format: { type: "json_object" },
        max_tokens: 4096,
        messages: [
          {
            role: "system",
            content: systemPrompt,
          },
          {
            role: "user",
            content: [
              {
                type: "text",
                text: "Leé esta captura y extraé todos los movimientos visibles según las instrucciones.",
              },
              {
                type: "image_url",
                image_url: {
                  url: dataUrl,
                },
              },
            ],
          },
        ],
      }),
    });

    const raw = await res.text();

    if (!res.ok) {
      console.error("OpenAI devolvió un error:", res.status, raw);
      return new Response(
        JSON.stringify({
          error: `OpenAI → ${res.status}`,
          detail: raw.slice(0, 500),
        }),
        {
          status: 500,
          headers: { ...CORS_HEADERS, "Content-Type": "application/json" },
        },
      );
    }

    let data;
    try {
      data = JSON.parse(raw);
    } catch {
      console.error("Respuesta de OpenAI no fue JSON válido:", raw);
      return new Response(JSON.stringify({ error: "OpenAI: respuesta no-JSON" }), {
        status: 500,
        headers: { ...CORS_HEADERS, "Content-Type": "application/json" },
      });
    }

    const contenido = data?.choices?.[0]?.message?.content;

    if (!contenido) {
      console.error("OpenAI no devolvió contenido esperado:", JSON.stringify(data));
      return new Response(JSON.stringify({ error: "OpenAI: sin contenido en la respuesta" }), {
        status: 500,
        headers: { ...CORS_HEADERS, "Content-Type": "application/json" },
      });
    }

    let resultado;
    try {
      resultado = JSON.parse(contenido);
    } catch {
      console.error("Contenido de OpenAI no fue JSON válido:", contenido);
      return new Response(JSON.stringify({ error: "OpenAI: contenido no-JSON" }), {
        status: 500,
        headers: { ...CORS_HEADERS, "Content-Type": "application/json" },
      });
    }

    const movimientos = Array.isArray(resultado?.movimientos)
      ? resultado.movimientos
      : [];

    return new Response(JSON.stringify({ movimientos }), {
      status: 200,
      headers: { ...CORS_HEADERS, "Content-Type": "application/json" },
    });
  } catch (e) {
    console.error(e);

    return new Response(
      JSON.stringify({
        error: e instanceof Error ? e.message : "Error inesperado",
      }),
      {
        status: 500,
        headers: { ...CORS_HEADERS, "Content-Type": "application/json" },
      },
    );
  }
});
