import { GoogleGenAI, Type } from "@google/genai";

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

export interface LeadData {
  id: string;
  remark: string;
  disposition: string;
  droppedReason: string;
}

export interface AnalyzedLead {
  id: string;
  ai_result: string;
}

export async function analyzeLeadRemarks(leads: LeadData[]): Promise<AnalyzedLead[]> {
  if (!leads || leads.length === 0) return [];

  const prompt = `You are a CRM and Sales Expert. I have a list of remarks, dispositions, and dropped reasons from qualified leads that did not convert.
Analyze these details and identify the top 3 or 4 generic reasons why these leads are not converting (e.g., "Price Too High", "Timing Issue", "Competitor Chosen", "Unresponsive").
Then, for each lead, assign one of these generic reasons based on its remark, disposition, and dropped reason. If the details are empty or unclear, assign "Unknown/Other".
Return the result as a JSON array of objects, where each object has the 'id' of the lead and the 'ai_result' (the generic reason).
Ensure you use a maximum of 4 distinct reasons across all leads.

Here is the data:
${JSON.stringify(leads, null, 2)}`;

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.1-pro-preview",
      contents: prompt,
      config: {
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              id: {
                type: Type.STRING,
                description: "The ID of the lead",
              },
              ai_result: {
                type: Type.STRING,
                description: "The generic reason for non-conversion (max 4 distinct reasons across all)",
              },
            },
            required: ["id", "ai_result"],
          },
        },
      },
    });

    const text = response.text;
    if (!text) throw new Error("No response from AI");
    
    const result: AnalyzedLead[] = JSON.parse(text);
    return result;
  } catch (error) {
    console.error("Error analyzing leads:", error);
    throw error;
  }
}
