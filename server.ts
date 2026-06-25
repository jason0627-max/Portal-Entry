import express from "express";
import path from "path";
import dotenv from "dotenv";
import { createServer as createViteServer } from "vite";
import { GoogleGenAI, Type } from "@google/genai";

// Load environment variables
dotenv.config();

// Define standard parameter types
interface ParameterDef {
  id: string;
  name: string;
  unit: string;
  min: number;
  max: number;
  target: string | number;
}

const PARAMETER_DEFS: ParameterDef[] = [
  { id: "pre_heating_temp", name: "Pre heating temp of Pulp", unit: "C", min: 50, max: 70, target: 60 },
  { id: "pasteurization_temp", name: "Pasteurization Temp of Pulp", unit: "C", min: 104, max: 110, target: 107 },
  { id: "filling_temp", name: "Filling Temp of Pulp", unit: "C", min: 15, max: 35, target: 30 },
  { id: "net_weight", name: "Net wt of pulp in drum", unit: "Kg", min: 223, max: 224, target: 223 },
  { id: "brix_of_pulp", name: "Brix of Pulp", unit: "Degree", min: 21.7, max: 22.5, target: 21.7 },
  { id: "acidity", name: "Acidity", unit: "%", min: 0.5, max: 1.1, target: 0.6 },
  { id: "consistency", name: "Consistency", unit: "cm / 30sec", min: 0, max: 8, target: 8 },
  { id: "black_specks", name: "Black specks / 10 gm", unit: "Nos", min: 0, max: 5, target: 0 },
  { id: "brown_specks", name: "Brown specks / 10 gm", unit: "Nos", min: 0, max: 15, target: 0 },
  { id: "initial_brix", name: "Initial Brix", unit: "Degree", min: 13.5, max: 18, target: 14 },
  { id: "raw_mango_brix", name: "Raw mango Brix", unit: "Degree", min: 5.00, max: 12.00, target: 9.00 },
  { id: "l_value", name: "L value D65/10", unit: "value", min: 0, max: 100, target: 50 },
  { id: "a_value", name: "a value D65/10", unit: "value", min: 0, max: 25, target: 13 },
  { id: "b_value", name: "b value D65/10", unit: "value", min: 0, max: 40, target: 27 },
  { id: "flavour", name: "Flavour", unit: "-", min: 0, max: 0, target: "Typical Totapuri" },
  { id: "colour", name: "Colour", unit: "-", min: 0, max: 0, target: "Golden Yellow" },
  { id: "taste", name: "Taste", unit: "-", min: 0, max: 0, target: "Natural Totapuri" }
];

function parseTextProgrammatically(rawText: string, customMappings: any[] = []): { reports: any[]; isFallback: boolean } {
  const lines = rawText.split(/\r?\n/).map(l => l.trim()).filter(l => l.length > 0);
  if (lines.length === 0) {
    return { reports: [], isFallback: true };
  }

  // Helper to match a custom or default mapping to a target parameter ID
  function findParamId(text: string): string | null {
    const cleanText = text.toLowerCase().trim();
    
    // Check custom mappings first
    if (customMappings && Array.isArray(customMappings)) {
      for (const m of customMappings) {
        if (m.userHeader && cleanText.includes(m.userHeader.toLowerCase())) {
          return m.portalId;
        }
      }
    }

    // Default keyword matching rules
    if (cleanText.includes("pre heating") || cleanText.includes("preheat") || cleanText.includes("pre-heat") || cleanText.includes("pre_heating")) {
      return "pre_heating_temp";
    }
    if (cleanText.includes("pasteur") || cleanText.includes("past temp") || cleanText.includes("past.")) {
      return "pasteurization_temp";
    }
    if (cleanText.includes("filling temp") || cleanText.includes("fill temp")) {
      return "filling_temp";
    }
    if (cleanText.includes("net wt") || cleanText.includes("net weight") || cleanText.includes("net.wt") || cleanText.includes("drum wt")) {
      return "net_weight";
    }
    if (cleanText.includes("initial brix") || cleanText.includes("init brix")) {
      return "initial_brix";
    }
    if (cleanText.includes("raw mango") || cleanText.includes("raw brix") || cleanText.includes("mango brix")) {
      return "raw_mango_brix";
    }
    if (cleanText.includes("brix of pulp") || (cleanText.includes("brix") && !cleanText.includes("initial") && !cleanText.includes("raw") && !cleanText.includes("mango"))) {
      return "brix_of_pulp";
    }
    if (cleanText.includes("acidity") || cleanText.includes("acid")) {
      return "acidity";
    }
    if (cleanText.includes("consistency") || cleanText.includes("consis")) {
      return "consistency";
    }
    if (cleanText.includes("black speck") || (cleanText.includes("black") && cleanText.includes("speck"))) {
      return "black_specks";
    }
    if (cleanText.includes("brown speck") || (cleanText.includes("brown") && cleanText.includes("speck"))) {
      return "brown_specks";
    }
    if (cleanText.includes("l value") || cleanText.includes("l-value") || cleanText.includes("l_value")) {
      return "l_value";
    }
    if (cleanText.includes("a value") || cleanText.includes("a-value") || cleanText.includes("a_value")) {
      return "a_value";
    }
    if (cleanText.includes("b value") || cleanText.includes("b-value") || cleanText.includes("b_value")) {
      return "b_value";
    }
    if (cleanText.includes("flavour") || cleanText.includes("flavor")) {
      return "flavour";
    }
    if (cleanText.includes("colour") || cleanText.includes("color")) {
      return "colour";
    }
    if (cleanText.includes("taste")) {
      return "taste";
    }

    return null;
  }

  // Let's check if the text is row-based (each line starts with an hour like "01:00" or similar)
  const rowPatternHour = /^(\d{1,2}[:.]\d{2})\b/;
  let isRowBasedWithHour = false;
  
  for (const line of lines) {
    if (rowPatternHour.test(line)) {
      isRowBasedWithHour = true;
      break;
    }
  }

  const reportsMap: { [hour: string]: { [paramId: string]: { value: string; remark: string } } } = {};

  if (isRowBasedWithHour) {
    for (const line of lines) {
      const match = line.match(rowPatternHour);
      if (!match) continue;
      
      const hourRaw = match[1];
      let hourNum = parseInt(hourRaw.split(/[:.]/)[0], 10);
      if (isNaN(hourNum)) continue;
      const hourStr = `${String(hourNum).padStart(2, "0")}:00`;

      const remainingText = line.substring(match[0].length).trim();
      const parts = remainingText.split(/\t|,| {2,}/).map(p => p.trim()).filter(Boolean);
      if (parts.length < 1) continue;

      const matchedParamId = findParamId(parts[0]);
      if (matchedParamId) {
        const value = parts[1] || "";
        const remark = parts[2] || "";
        
        if (!reportsMap[hourStr]) {
          reportsMap[hourStr] = {};
        }
        reportsMap[hourStr][matchedParamId] = { value, remark };
      }
    }
  } else {
    const headerLine = lines[0];
    const headers = headerLine.split(/\t|,| {2,}/).map(h => h.trim());
    
    const hourCols: { colIndex: number; hourStr: string }[] = [];
    headers.forEach((header, index) => {
      const hMatch = header.match(/^(\d{1,2})[:.]?(\d{2})?$/) || header.match(/^(\d{1,2})\s*(?:am|pm|AM|PM)$/);
      if (hMatch) {
        let hourNum = parseInt(hMatch[1], 10);
        if (!isNaN(hourNum)) {
          const hourStr = `${String(hourNum).padStart(2, "0")}:00`;
          hourCols.push({ colIndex: index, hourStr });
        }
      }
    });

    if (hourCols.length > 0) {
      for (let i = 1; i < lines.length; i++) {
        const lineParts = lines[i].split(/\t|,| {2,}/).map(p => p.trim());
        if (lineParts.length < 1) continue;

        const matchedParamId = findParamId(lineParts[0]);
        if (matchedParamId) {
          hourCols.forEach(col => {
            const val = lineParts[col.colIndex] || "";
            if (val) {
              if (!reportsMap[col.hourStr]) {
                reportsMap[col.hourStr] = {};
              }
              reportsMap[col.hourStr][matchedParamId] = { value: val, remark: "" };
            }
          });
        }
      }
    } else {
      const defaultHour = "13:00";
      reportsMap[defaultHour] = {};
      
      for (const line of lines) {
        const parts = line.split(/\t|,| {2,}/).map(p => p.trim()).filter(Boolean);
        if (parts.length < 1) continue;

        const matchedParamId = findParamId(parts[0]);
        if (matchedParamId) {
          const value = parts[1] || "";
          const remark = parts[2] || "";
          reportsMap[defaultHour][matchedParamId] = { value, remark };
        }
      }
    }
  }

  const reports: any[] = [];
  const sortedHours = Object.keys(reportsMap).sort();
  
  for (const hr of sortedHours) {
    const reportParams = PARAMETER_DEFS.map(pDef => {
      const extracted = reportsMap[hr][pDef.id];
      return {
        id: pDef.id,
        originalKey: pDef.name,
        value: extracted ? extracted.value : null,
        remark: extracted ? extracted.remark : null,
        matchConfidence: extracted ? "high" : "none" as any
      };
    });
    
    reports.push({
      hour: hr,
      parameters: reportParams
    });
  }

  return { reports, isFallback: true };
}

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json({ limit: "10mb" }));

  // Shared Gemini client utility (lazy initialized)
  let aiClient: GoogleGenAI | null = null;
  function getAiClient() {
    if (!aiClient) {
      const apiKey = process.env.GEMINI_API_KEY;
      if (!apiKey) {
        throw new Error("GEMINI_API_KEY is not configured in environment secrets.");
      }
      aiClient = new GoogleGenAI({
        apiKey,
        httpOptions: {
          headers: {
            "User-Agent": "aistudio-build"
          }
        }
      });
    }
    return aiClient;
  }

  // API to parse Excel/Pasted Raw text
  app.post("/api/parse-excel", async (req, res) => {
    try {
      const { rawText, customMappings } = req.body;
      if (!rawText || typeof rawText !== "string" || !rawText.trim()) {
        return res.status(400).json({ error: "No text data provided for parsing." });
      }

      const ai = getAiClient();

      let learnedMappingsInstruction = "";
      if (customMappings && Array.isArray(customMappings) && customMappings.length > 0) {
        learnedMappingsInstruction = `\nCRITICAL USER PREFERENCES (LEARNED CUSTOM MAPPINGS):
The user has defined these custom column-to-parameter mappings over time. You MUST prioritize matching these keys/headers/row-labels to these specific parameter IDs over standard defaults:
${customMappings.map((m: any) => `- Row/Column/Key containing "${m.userHeader}" MUST map to parameter ID "${m.portalId}"`).join("\n")}
Always apply these learned mappings when matching headers.`;
      }

      const systemInstruction = `You are an expert industrial quality control analyst in a pulp processing factory.
Your task is to analyze raw text pasted from a quality spreadsheet or table and extract target quality control parameters.

IMPORTANT: The user's pasted data can represent a SINGLE hour, or it can represent MULTIPLE hours (e.g., columns or blocks representing up to 24 different hours of a day, such as '1:00', '2:00', ..., '24:00' or similar hourly slots). 
If the data contains multiple hourly columns, hourly rows, or hourly sections, you MUST segregate the parameter values by hour and return a list of hourly reports!
For sheets with only a single hour of data, or if no explicit hour is specified, assign a default logical hour (e.g. "13:00") and return exactly 1 report in the reports list.

We have exactly 17 target parameters to match and extract:
1. "pre_heating_temp" - Pre heating temp of Pulp (Unit: C, Range: 50-70, Target: 60)
2. "pasteurization_temp" - Pasteurization Temp of Pulp (Unit: C, Range: 104-110, Target: 107)
3. "filling_temp" - Filling Temp of Pulp (Unit: C, Range: 15-35, Target: 30)
4. "net_weight" - Net wt of pulp in drum (Unit: Kg, Range: 223-224, Target: 223)
5. "brix_of_pulp" - Brix of Pulp (Unit: Degree, Range: 21.7-22.5, Target: 21.7)
6. "acidity" - Acidity (Unit: %, Range: 0.5-1.1, Target: 0.6)
7. "consistency" - Consistency (Unit: cm / 30sec, Range: 0-8, Target: 8)
8. "black_specks" - Black specks / 10 gm (Unit: Nos, Range: 0-5, Target: 0)
9. "brown_specks" - Brown specks / 10 gm (Unit: Nos, Range: 0-15, Target: 0)
10. "initial_brix" - Initial Brix (Unit: Degree, Range: 13.5-18, Target: 14)
11. "raw_mango_brix" - Raw mango Brix (Unit: Degree, Range: 5.00-12.00, Target: 9.00)
12. "l_value" - L value D65/10 (Unit: value, Range: 0-100, Target: 50)
13. "a_value" - a value D65/10 (Unit: value, Range: 0-25, Target: 13)
14. "b_value" - b value D65/10 (Unit: value, Range: 0-40, Target: 27)
15. "flavour" - Flavour (Unit: -, Range: 0-0, Target: Typical Totapuri)
16. "colour" - Colour (Unit: -, Range: 0-0, Target: Golden Yellow)
17. "taste" - Taste (Unit: -, Range: 0-0, Target: Natural Totapuri)

${learnedMappingsInstruction}

CRITICAL ACCURACY & SEMANTIC SAFETY GUARDRAILS:
1. NEVER duplicate a single source value (like "60.4") to both "pre_heating_temp" and "pasteurization_temp" unless BOTH rows in the original text explicitly have that identical value.
2. TEMPERATURE VERIFICATION:
   - "pre_heating_temp" is always in the 50 to 70 range (e.g., 59.5, 60.4).
   - "pasteurization_temp" is always in the 104 to 110 range (e.g., 108.8, 109.8).
   - If a source key says "Pasteuriza" or "Pulp Pasteurization Temp" or "Pasteurisation", you MUST map it to "pasteurization_temp", NOT "pre_heating_temp". Do NOT map a ~60 C value to "pasteurization_temp" — that is always pre-heating!
3. BRIX VERIFICATION:
   - "brix_of_pulp" is always in the 21.7 to 22.5 range (e.g., 22.24).
   - "initial_brix" is always in the 13.5 to 18 range (e.g., 15.0).
   - "raw_mango_brix" is always in the 5.00 to 12.00 range (e.g., 7.7).
   - Never cross-map or confuse these three different brix levels.

Guidelines:
- Carefully inspect table layouts (row-based or column-based) and extract values for each detected hour.
- Normalize the hour field to "HH:00" format (e.g. "01:00", "02:00", ..., "13:00", ..., "24:00").
- If a parameter's value is present for an hour, extract it as a clean string (e.g., "108.8", "62", "Golden Yellow").
- Extract any comments or notes associated with that parameter or cell into 'remark'.
- If a parameter is not present, set 'value' to null and 'matchConfidence' to 'none'.
- For 'matchConfidence', use 'high', 'medium', 'low', or 'none'.`;

      const prompt = `Here is the raw copy-pasted Excel table or text. Please analyze and parse it carefully:
--- START OF COPIED DATA ---
${rawText}
--- END OF COPIED DATA ---`;

      let parsedJson;
      try {
        const response = await ai.models.generateContent({
          model: "gemini-3.5-flash",
          contents: prompt,
          config: {
            systemInstruction,
            responseMimeType: "application/json",
            responseSchema: {
              type: Type.OBJECT,
              properties: {
                reports: {
                  type: Type.ARRAY,
                  description: "Array of extracted hourly quality reports",
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      hour: {
                        type: Type.STRING,
                        description: "The hour of the report in HH:00 format (e.g., '01:00', '02:00', ..., '24:00')."
                      },
                      parameters: {
                        type: Type.ARRAY,
                        description: "Array of exactly 17 parameter extraction results mapped to our standard IDs",
                        items: {
                          type: Type.OBJECT,
                          properties: {
                            id: {
                              type: Type.STRING,
                              description: "The standard parameter ID matching the list"
                            },
                            originalKey: {
                              type: Type.STRING,
                              description: "The header or text row name from the user's Excel that matched this parameter, or null"
                            },
                            value: {
                              type: Type.STRING,
                              description: "The extracted numerical or text result value. Null if not found."
                            },
                            remark: {
                              type: Type.STRING,
                              description: "The extracted remark or comment related to this parameter for this hour. Null if not found."
                            },
                            matchConfidence: {
                              type: Type.STRING,
                              description: "How confident you are in this match: high, medium, low, none"
                            }
                          },
                          required: ["id", "matchConfidence"]
                        }
                      }
                    },
                    required: ["hour", "parameters"]
                  }
                }
              },
              required: ["reports"]
            }
          }
        });

        const responseText = response.text;
        if (!responseText) {
          throw new Error("Empty response from AI model.");
        }
        parsedJson = JSON.parse(responseText.trim());
      } catch (geminiError: any) {
        console.log("[Status] Primary model temporarily busy, trying fallback model...");
        try {
          const responseFallback = await ai.models.generateContent({
            model: "gemini-3.1-flash-lite",
            contents: prompt,
            config: {
              systemInstruction,
              responseMimeType: "application/json",
              responseSchema: {
                type: Type.OBJECT,
                properties: {
                  reports: {
                    type: Type.ARRAY,
                    description: "Array of extracted hourly quality reports",
                    items: {
                      type: Type.OBJECT,
                      properties: {
                        hour: {
                          type: Type.STRING,
                          description: "The hour of the report in HH:00 format (e.g., '01:00', '02:00', ..., '24:00')."
                        },
                        parameters: {
                          type: Type.ARRAY,
                          description: "Array of exactly 17 parameter extraction results mapped to our standard IDs",
                          items: {
                            type: Type.OBJECT,
                            properties: {
                              id: {
                                type: Type.STRING,
                                description: "The standard parameter ID matching the list"
                              },
                              originalKey: {
                                type: Type.STRING,
                                description: "The header or text row name from the user's Excel that matched this parameter, or null"
                              },
                              value: {
                                type: Type.STRING,
                                description: "The extracted numerical or text result value. Null if not found."
                              },
                              remark: {
                                type: Type.STRING,
                                description: "The extracted remark or comment related to this parameter for this hour. Null if not found."
                              },
                              matchConfidence: {
                                type: Type.STRING,
                                description: "How confident you are in this match: high, medium, low, none"
                              }
                            },
                            required: ["id", "matchConfidence"]
                          }
                        }
                      },
                      required: ["hour", "parameters"]
                    }
                  }
                },
                required: ["reports"]
              }
            }
          });

          const responseTextFallback = responseFallback.text;
          if (!responseTextFallback) {
            throw new Error("Empty response from fallback model.");
          }
          parsedJson = JSON.parse(responseTextFallback.trim());
        } catch (fallbackError: any) {
          console.log("[Status] Upstream API is at high demand. Activating server-side local regex mapping parser.");
          parsedJson = parseTextProgrammatically(rawText, customMappings);
        }
      }

      // Backwards-compatible fallbacks:
      if (parsedJson.reports && parsedJson.reports.length > 0) {
        if (!parsedJson.parameters) {
          parsedJson.parameters = parsedJson.reports[0].parameters;
        }
      } else {
        parsedJson.reports = [];
      }

      res.json(parsedJson);

    } catch (error: any) {
      console.error("AI Parser Error:", error);
      res.status(500).json({ error: error.message || "Failed to analyze raw Excel data" });
    }
  });

  // Serve static files / Vite middleware
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa"
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on port ${PORT}`);
  });
}

startServer().catch((err) => {
  console.error("Failed to start server:", err);
});
