import OpenAI from "openai";

export type SummaryResult = {
  summary: string;
  bullets: string[];
};

const MODEL_TIMEOUT_MS = 25000;

function parseJSONFromText(text: string): SummaryResult {
  const normalized = text.trim();
  const directTry = (() => {
    try {
      return JSON.parse(normalized) as SummaryResult;
    } catch {
      return null;
    }
  })();

  if (directTry?.summary && Array.isArray(directTry.bullets)) {
    return {
      summary: String(directTry.summary).trim(),
      bullets: directTry.bullets.map((b) => String(b).trim()).filter(Boolean).slice(0, 3)
    };
  }

  const blockMatch = normalized.match(/\{[\s\S]*\}/);
  if (!blockMatch) {
    throw new Error("模型返回内容无法解析");
  }

  const parsed = JSON.parse(blockMatch[0]) as SummaryResult;
  return {
    summary: String(parsed.summary ?? "").trim(),
    bullets: Array.isArray(parsed.bullets)
      ? parsed.bullets.map((b) => String(b).trim()).filter(Boolean).slice(0, 3)
      : []
  };
}

export async function summarizeWithDeepSeek(prompt: string): Promise<SummaryResult> {
  const apiKey = process.env.DEEPSEEK_API_KEY;
  const baseURL = process.env.DEEPSEEK_BASE_URL ?? "https://api.deepseek.com";
  const model = process.env.DEEPSEEK_MODEL ?? "deepseek-chat";

  if (!apiKey) {
    throw new Error("服务端缺少 DEEPSEEK_API_KEY 环境变量");
  }

  const client = new OpenAI({ apiKey, baseURL, timeout: MODEL_TIMEOUT_MS });
  const completion = await client.chat.completions.create({
    model,
    temperature: 0.3,
    messages: [
      {
        role: "system",
        content: "你是严谨的中文摘要助手。必须返回有效 JSON，且字段符合要求。"
      },
      { role: "user", content: prompt }
    ]
  });

  const text = completion.choices[0]?.message?.content?.trim();
  if (!text) {
    throw new Error("模型未返回可用内容");
  }

  const parsed = parseJSONFromText(text);
  if (!parsed.summary) {
    throw new Error("模型返回缺少 summary");
  }
  if (parsed.bullets.length < 3) {
    const fallbackBullet = parsed.summary.slice(0, 40);
    while (parsed.bullets.length < 3) {
      parsed.bullets.push(fallbackBullet);
    }
  }

  return {
    summary: parsed.summary,
    bullets: parsed.bullets.slice(0, 3)
  };
}
