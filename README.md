# Web Summarize

使用 Next.js 构建的网页内容总结工具：输入 URL，服务端抓取正文并调用 DeepSeek（OpenAI 兼容）生成中文摘要。

## 功能

- 输入网页链接并一键总结
- 自动提取正文（Readability + Cheerio 兜底）
- 输出标题、简要总结和 3 条要点
- 本地历史记录与结果复制
- 10 分钟服务端缓存，减少重复请求

## 环境变量

复制 `.env.example` 为 `.env.local` 并填写：

```bash
DEEPSEEK_API_KEY=your_api_key_here
DEEPSEEK_BASE_URL=https://api.deepseek.com
DEEPSEEK_MODEL=deepseek-chat
```

## 本地运行

```bash
npm install
npm run dev
```

## 部署（Vercel）

1. 将项目推送到 Git 仓库并导入 Vercel。
2. 在 Vercel 项目设置中添加环境变量：
   - `DEEPSEEK_API_KEY`
   - `DEEPSEEK_BASE_URL`
   - `DEEPSEEK_MODEL`
3. 触发部署后即可使用。
