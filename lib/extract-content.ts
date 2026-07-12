import { Readability } from "@mozilla/readability";
import { load } from "cheerio";
import { JSDOM } from "jsdom";

const FETCH_TIMEOUT_MS = 20000;
const MAX_CONTENT_CHARS = 12000;
const MAX_HTML_FOR_READABILITY = 1_200_000;
const RETRY_ATTEMPTS = 2;
const READER_FALLBACK_TIMEOUT_MS = 15000;

export type ExtractedPage = {
  title: string;
  content: string;
  readingTime: number;
};

function normalizeText(text: string): string {
  return text.replace(/\s+/g, " ").trim();
}

function estimateReadingTime(text: string): number {
  const words = text.split(/\s+/).filter(Boolean).length;
  return Math.max(1, Math.ceil(words / 220));
}

function fallbackExtract(html: string): { title: string; content: string } {
  const $ = load(html);
  $("script,style,noscript,svg,header,footer,nav,aside").remove();
  const title = normalizeText($("title").first().text()) || "Untitled";
  const paragraphs = $("article p, main p, p")
    .map((_, el) => normalizeText($(el).text()))
    .get()
    .filter((line) => line.length > 30);
  const content = normalizeText(paragraphs.join("\n"));
  return { title, content };
}

function detectCharset(contentType: string | null, bytes: Uint8Array): string {
  const fromHeader = contentType?.match(/charset=([^;]+)/i)?.[1]?.trim().toLowerCase();
  if (fromHeader) {
    return fromHeader;
  }

  const probe = new TextDecoder("latin1").decode(bytes.subarray(0, Math.min(bytes.length, 4096)));
  const fromMeta = probe.match(/<meta[^>]+charset=["']?\s*([a-zA-Z0-9\-_]+)/i)?.[1]?.toLowerCase();
  if (fromMeta) {
    return fromMeta;
  }

  const fromHttpEquiv = probe
    .match(/<meta[^>]+http-equiv=["']content-type["'][^>]*content=["'][^"']*charset=([^"';\s>]+)/i)?.[1]
    ?.toLowerCase();
  if (fromHttpEquiv) {
    return fromHttpEquiv;
  }

  return "utf-8";
}

function decodeHtml(bytes: Uint8Array, contentType: string | null): string {
  const charset = detectCharset(contentType, bytes);
  try {
    return new TextDecoder(charset).decode(bytes);
  } catch {
    return new TextDecoder("utf-8").decode(bytes);
  }
}

async function fetchHtml(url: string, signal: AbortSignal): Promise<string> {
  const response = await fetch(url, {
    headers: {
      "User-Agent":
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36",
      Accept:
        "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
      "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
      "Cache-Control": "no-cache",
      Pragma: "no-cache"
    },
    signal,
    redirect: "follow"
  });

  if (!response.ok) {
    throw new Error(`网页抓取失败，状态码 ${response.status}`);
  }

  const bytes = new Uint8Array(await response.arrayBuffer());
  return decodeHtml(bytes, response.headers.get("content-type"));
}

function extractFromHtml(html: string, url: string): ExtractedPage {
  const fallback = fallbackExtract(html);
  const htmlForReadability =
    html.length > MAX_HTML_FOR_READABILITY ? html.slice(0, MAX_HTML_FOR_READABILITY) : html;
  const dom = new JSDOM(htmlForReadability, { url });
  const reader = new Readability(dom.window.document);
  const article = reader.parse();

  const readabilityContent = normalizeText(article?.textContent ?? "");
  const title = normalizeText(article?.title ?? fallback.title);
  const content = readabilityContent.length > 200 ? readabilityContent : fallback.content;
  if (!content || content.length < 120) {
    throw new Error("正文提取失败，内容过少");
  }

  const trimmedContent = content.slice(0, MAX_CONTENT_CHARS);
  return {
    title: title || fallback.title || "Untitled",
    content: trimmedContent,
    readingTime: estimateReadingTime(trimmedContent)
  };
}

function stripMarkdownSyntax(markdown: string): string {
  return markdown
    .replace(/!\[[^\]]*]\([^)]*\)/g, " ")
    .replace(/\[([^\]]+)]\(([^)]+)\)/g, "$1")
    .replace(/`{1,3}[^`]*`{1,3}/g, " ")
    .replace(/^#{1,6}\s*/gm, "")
    .replace(/^>\s*/gm, "")
    .replace(/[*_~]/g, "");
}

function extractFromReaderMarkdown(markdown: string): ExtractedPage {
  const title = normalizeText(markdown.match(/^Title:\s*(.+)$/m)?.[1] ?? "Untitled");
  const contentStart = markdown.indexOf("Markdown Content:");
  const rawBody = contentStart >= 0 ? markdown.slice(contentStart + "Markdown Content:".length) : markdown;
  const content = normalizeText(stripMarkdownSyntax(rawBody)).slice(0, MAX_CONTENT_CHARS);

  if (content.length < 120) {
    throw new Error("正文提取失败，内容过少");
  }

  return {
    title,
    content,
    readingTime: estimateReadingTime(content)
  };
}

async function fetchReaderFallback(url: string): Promise<string> {
  const readerUrl = `https://r.jina.ai/http://${new URL(url).host}${new URL(url).pathname}${new URL(url).search}`;
  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), READER_FALLBACK_TIMEOUT_MS);

  try {
    const response = await fetch(readerUrl, {
      headers: {
        "User-Agent":
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36",
        "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8"
      },
      signal: controller.signal,
      redirect: "follow"
    });

    if (!response.ok) {
      throw new Error(`Reader 抓取失败，状态码 ${response.status}`);
    }
    return response.text();
  } finally {
    clearTimeout(timeoutId);
  }
}

export async function extractMainContent(url: string): Promise<ExtractedPage> {
  let lastError: unknown;

  for (let attempt = 1; attempt <= RETRY_ATTEMPTS; attempt += 1) {
    const controller = new AbortController();
    const timeoutId = setTimeout(() => controller.abort(), FETCH_TIMEOUT_MS);
    try {
      const html = await fetchHtml(url, controller.signal);
      return extractFromHtml(html, url);
    } catch (error) {
      lastError = error;
      if (attempt < RETRY_ATTEMPTS) {
        continue;
      }
    } finally {
      clearTimeout(timeoutId);
    }
  }

  if (lastError instanceof Error && lastError.name === "AbortError") {
    throw new Error("网页抓取超时，请稍后重试");
  }

  try {
    const markdown = await fetchReaderFallback(url);
    return extractFromReaderMarkdown(markdown);
  } catch (fallbackError) {
    if (fallbackError instanceof Error && fallbackError.name === "AbortError") {
      throw new Error("网页抓取超时，请稍后重试");
    }
  }

  if (lastError instanceof TypeError) {
    throw new Error("网页抓取失败，目标站点可能限制了访问");
  }
  if (lastError instanceof Error) {
    throw lastError;
  }
  throw new Error("网页抓取失败，请稍后重试");
}
