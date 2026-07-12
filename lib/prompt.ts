export function buildSummaryPrompt(input: {
  url: string;
  title: string;
  content: string;
}): string {
  return [
    "你是一个专业网页编辑，请将网页正文总结为简洁中文结果。",
    "输出要求：",
    "1) 仅输出 JSON，不要输出多余解释。",
    '2) JSON 字段固定为：{"summary":"...","bullets":["...","...","..."]}。',
    "3) summary 为 80-140 字，语言清晰自然。",
    "4) bullets 必须恰好 3 条，每条 20-40 字。",
    "5) 如果原文信息不足，请按可确认事实总结，不要编造。",
    "",
    `网址: ${input.url}`,
    `标题: ${input.title}`,
    "正文:",
    input.content
  ].join("\n");
}
