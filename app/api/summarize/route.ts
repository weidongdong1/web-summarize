import { NextResponse } from "next/server";
import { z } from "zod";
import { summarizeWithDeepSeek } from "@/lib/deepseek-client";
import { extractMainContent } from "@/lib/extract-content";
import { buildSummaryPrompt } from "@/lib/prompt";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

const requestSchema = z.object({
  url: z.string().url("请输入合法网址")
});

type SummaryPayload = {
  title: string;
  summary: string;
  bullets: string[];
  readingTime: number;
  sourceUrl: string;
  cached: boolean;
};

const CACHE_TTL_MS = 10 * 60 * 1000;
const API_TIMEOUT_MS = 60000;
const summaryCache = new Map<string, { expiresAt: number; data: Omit<SummaryPayload, "cached"> }>();

function normalizeUrl(url: string): string {
  const parsed = new URL(url);
  if (!["http:", "https:"].includes(parsed.protocol)) {
    throw new Error("仅支持 http/https 链接");
  }
  parsed.hash = "";
  return parsed.toString();
}

function getCachedSummary(url: string): Omit<SummaryPayload, "cached"> | null {
  const cached = summaryCache.get(url);
  if (!cached) {
    return null;
  }
  if (cached.expiresAt <= Date.now()) {
    summaryCache.delete(url);
    return null;
  }
  return cached.data;
}

export async function POST(request: Request) {
  const startedAt = Date.now();
  try {
    const input = requestSchema.safeParse(await request.json());
    if (!input.success) {
      return NextResponse.json(
        {
          error: "请求参数错误",
          detail: input.error.issues[0]?.message ?? "未知参数错误"
        },
        { status: 400 }
      );
    }

    const sourceUrl = normalizeUrl(input.data.url);
    const cached = getCachedSummary(sourceUrl);
    if (cached) {
      console.info(`[summarize] cache-hit url=${sourceUrl} costMs=${Date.now() - startedAt}`);
      return NextResponse.json({ ...cached, cached: true } satisfies SummaryPayload);
    }

    const payload = await Promise.race([
      (async (): Promise<Omit<SummaryPayload, "cached">> => {
        const extracted = await extractMainContent(sourceUrl);
        const prompt = buildSummaryPrompt({
          url: sourceUrl,
          title: extracted.title,
          content: extracted.content
        });
        const summarized = await summarizeWithDeepSeek(prompt);

        return {
          title: extracted.title,
          summary: summarized.summary,
          bullets: summarized.bullets,
          readingTime: extracted.readingTime,
          sourceUrl
        };
      })(),
      new Promise<never>((_, reject) => {
        setTimeout(() => reject(new Error("总结超时，请稍后重试")), API_TIMEOUT_MS);
      })
    ]);

    summaryCache.set(sourceUrl, { data: payload, expiresAt: Date.now() + CACHE_TTL_MS });
    console.info(`[summarize] success url=${sourceUrl} costMs=${Date.now() - startedAt}`);
    return NextResponse.json({ ...payload, cached: false } satisfies SummaryPayload);
  } catch (error) {
    const message = error instanceof Error ? error.message : "服务异常，请稍后重试";
    const status = /参数|合法|支持/.test(message)
      ? 400
      : /超时|抓取失败|提取失败/.test(message)
        ? 502
        : 500;
    console.error(`[summarize] failed costMs=${Date.now() - startedAt} message=${message}`);
    return NextResponse.json({ error: message }, { status });
  }
}
