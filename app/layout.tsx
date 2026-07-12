import type { Metadata } from "next";
import "antd/dist/reset.css";
import "./globals.css";

export const metadata: Metadata = {
  metadataBase: new URL(process.env.NEXT_PUBLIC_SITE_URL ?? "http://localhost:3000"),
  title: "Web Summarize · AI网页提炼",
  description: "输入任意网页，快速提炼正文并生成结构化摘要",
  icons: {
    icon: "/brand/app-icon.png",
    apple: "/brand/app-icon.png"
  },
  openGraph: {
    title: "Web Summarize · AI网页提炼",
    description: "把长网页压缩为清晰摘要、要点和阅读时间。",
    images: [
      {
        url: "/brand/og.png",
        width: 1200,
        height: 630,
        alt: "Web Summarize AI webpage summarizer"
      }
    ]
  }
};

export default function RootLayout({
  children
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="zh-CN">
      <body className="apple-shell">{children}</body>
    </html>
  );
}
