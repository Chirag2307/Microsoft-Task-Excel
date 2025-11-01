// src/utils/aiHelper.ts
export interface AIRequestOptions {
  endpoint: string;
  body: Record<string, any>;
}
const BASE_URL = "/ai";

export async function callAI({ endpoint, body }: AIRequestOptions) {
  try {
    const response = await fetch(`${BASE_URL}${endpoint}`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify(body),
    });

    if (!response.ok) throw new Error(`API error: ${response.status}`);

    const data = await response.json();
    return data;
  } catch (error) {
    console.error("AI API call failed:", error);
    throw error;
  }
}

/* --- Optional helper wrappers for readability --- */

export const aiText = (prompt: string) =>
  callAI({
    endpoint: "/text",
    body: {
      prompt,
      request_id: crypto.randomUUID(),
      model_id: process.env.AI_MODAL_ID,
      cache: true,
      user_id: "excel_addin_user",
    },
  });

export const aiSummary = (content: string) =>
  callAI({
    endpoint: "/summary",
    body: {
      content,
      length: "short",
      request_id: crypto.randomUUID(),
      model_id: process.env.AI_MODAL_ID,
      cache: true,
      user_id: "excel_addin_user",
    },
  });

export const aiExtract = (content: string, extract: string) =>
  callAI({
    endpoint: "/extract",
    body: {
      content,
      extract,
      request_id: crypto.randomUUID(),
      model_id: process.env.AI_MODAL_ID,
      cache: true,
      user_id: "excel_addin_user",
    },
  });
