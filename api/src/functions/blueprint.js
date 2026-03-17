// api/src/functions/blueprint.js
// POST /api/blueprint/extract
// Receives a Blueprint PDF (multipart, field name "file"), sends it to
// Azure OpenAI GPT-4o, and returns structured EstimationImport JSON.
//
// If AZURE_OPENAI_ENDPOINT / AZURE_OPENAI_KEY are not configured, returns the
// extraction prompt text so the user can paste it into M365 Copilot manually.

"use strict";

const { app }      = require("@azure/functions");
const { withAuth } = require("../shared/auth");

const AOAI_ENDPOINT = process.env.AZURE_OPENAI_ENDPOINT;
const AOAI_KEY      = process.env.AZURE_OPENAI_KEY;
const AOAI_DEPLOY   = process.env.AZURE_OPENAI_DEPLOYMENT   || "gpt-4o";
const AOAI_VER      = process.env.AZURE_OPENAI_API_VERSION  || "2024-02-15-preview";

const SYSTEM_PROMPT = `You are a Pega project estimation expert. Analyse the provided Pega Blueprint document.

Return ONLY a valid JSON object (no markdown, no explanation):
{
  "projectName": "string",
  "caseFeatures": [{"name":"string","itemMaturity":"New|Extend|OOB (Existing)","itemType":"Case Type|Stage|Epic|User Story","complexity":"OOTB|Low|Medium|High|Complex","channels":{"Web":bool,"Call Center":bool,"Mobile":bool,"Other":bool},"numSteps":number|null,"notes":"string"}],
  "interfaces": [{"interfaceName":"string","type":"Connect REST|Connect SOAP|Connect SQL|Connect HTTP|Connect MQ|Connect SAP|Service REST|Service SOAP|Pega|Other / Unknown","system":"string","complexity":"OOTB|Low|Medium|High|Complex","dataSourceExists":"Yes|No","numInterchanges":number,"notes":"string"}],
  "reports": [{"name":"string","type":"Emulate Existing|Brand New|Out of the Box|Correspondence","businessImpact":"Low|Medium|High","complexity":"Low|Medium|High","notes":"string"}],
  "sprintTasks": [{"taskName":"string","taskType":"Initiate Task|Infrastructure Task","inScope":"Yes|No","estimatedHrs":number,"notes":"string"}]
}`;

app.http("blueprint-extract", {
  methods:   ["POST", "OPTIONS"],
  authLevel: "anonymous",
  route:     "blueprint/extract",
  handler:   withAuth(async (req, ctx, _user, headers) => {

    // No Azure OpenAI configured — return manual Copilot prompt
    if (!AOAI_ENDPOINT || !AOAI_KEY) {
      return {
        status:   200,
        headers,
        jsonBody: {
          mode:    "manual",
          message: "Azure OpenAI is not configured. Use the prompt below in M365 Copilot with your Blueprint PDF attached, then use Import JSON in the app.",
          prompt:  SYSTEM_PROMPT.replace(
            "Analyse the provided Pega Blueprint document.",
            "Analyse the attached Pega Blueprint PDF."
          ),
        },
      };
    }

    // Read uploaded PDF
    let pdfBase64;
    try {
      const formData = await req.formData();
      const file     = formData.get("file");
      if (!file) throw new Error("No 'file' field in form data.");
      const buf  = await file.arrayBuffer();
      pdfBase64  = Buffer.from(buf).toString("base64");
    } catch (e) {
      return { status: 400, headers, jsonBody: { message: `File read error: ${e.message}` } };
    }

    // Call Azure OpenAI GPT-4o
    let raw = "";
    try {
      const resp = await fetch(
        `${AOAI_ENDPOINT}/openai/deployments/${AOAI_DEPLOY}/chat/completions?api-version=${AOAI_VER}`,
        {
          method:  "POST",
          headers: { "Content-Type": "application/json", "api-key": AOAI_KEY },
          body: JSON.stringify({
            messages: [
              { role: "system", content: SYSTEM_PROMPT },
              {
                role: "user",
                content: [
                  { type: "image_url", image_url: { url: `data:application/pdf;base64,${pdfBase64}` } },
                  { type: "text",      text: "Extract all Pega estimation data from this Blueprint. Return ONLY the JSON." },
                ],
              },
            ],
            max_tokens:  4096,
            temperature: 0.1,
          }),
        }
      );

      if (!resp.ok) {
        const err = await resp.json().catch(() => ({}));
        throw new Error(err?.error?.message || `Azure OpenAI returned ${resp.status}`);
      }

      const data = await resp.json();
      raw        = data.choices?.[0]?.message?.content || "";
    } catch (e) {
      ctx.log.error("Azure OpenAI error:", e.message);
      return { status: 502, headers, jsonBody: { message: `Extraction failed: ${e.message}` } };
    }

    // Parse and return JSON
    try {
      const clean  = raw.replace(/^```[a-z]*\n?/gm, "").replace(/```$/gm, "").trim();
      const parsed = JSON.parse(clean);
      return { status: 200, headers, jsonBody: { mode: "azure_openai", ...parsed } };
    } catch {
      return {
        status: 422, headers,
        jsonBody: { message: "Could not parse Azure OpenAI response as JSON.", raw },
      };
    }
  }),
});
