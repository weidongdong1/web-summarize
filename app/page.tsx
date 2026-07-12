"use client";

import {
  BookOutlined,
  ClockCircleOutlined,
  CopyOutlined,
  LinkOutlined,
  RocketOutlined,
  SafetyCertificateOutlined,
  ThunderboltOutlined
} from "@ant-design/icons";
import {
  Alert,
  Button,
  Card,
  Col,
  ConfigProvider,
  Flex,
  Form,
  Input,
  Layout,
  Menu,
  Row,
  Space,
  Tag,
  Typography
} from "antd";
import Image from "next/image";
import { useEffect, useMemo, useState } from "react";

type SummaryResponse = {
  title: string;
  summary: string;
  bullets: string[];
  readingTime: number;
  sourceUrl: string;
  cached: boolean;
};

const HISTORY_KEY = "web-summarize-history";
const MAX_HISTORY = 8;
const CLIENT_REQUEST_TIMEOUT_MS = 70000;
const menuItems = [
  { key: "summarize", label: "网页总结" },
  { key: "extract", label: "正文提取" },
  { key: "product", label: "产品能力" }
];
const featureItems = [
  {
    icon: <ThunderboltOutlined />,
    title: "快速提炼",
    description: "长网页几秒内压缩为可读摘要。"
  },
  {
    icon: <BookOutlined />,
    title: "结构清晰",
    description: "自动输出标题、总结、要点和阅读时间。"
  },
  {
    icon: <SafetyCertificateOutlined />,
    title: "轻量可信",
    description: "只处理你提交的网页链接，不打扰阅读流。"
  }
];

export default function HomePage() {
  const [form] = Form.useForm<{ url: string }>();
  const [url, setUrl] = useState("");
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [result, setResult] = useState<SummaryResponse | null>(null);
  const [history, setHistory] = useState<string[]>([]);
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    const cached = window.localStorage.getItem(HISTORY_KEY);
    if (!cached) return;
    try {
      const urls = JSON.parse(cached) as string[];
      if (Array.isArray(urls)) {
        setHistory(urls.filter(Boolean).slice(0, MAX_HISTORY));
      }
    } catch {
      window.localStorage.removeItem(HISTORY_KEY);
    }
  }, []);

  useEffect(() => {
    form.setFieldValue("url", url);
  }, [form, url]);

  const hasResult = useMemo(() => Boolean(result), [result]);

  function persistHistory(next: string[]) {
    setHistory(next);
    window.localStorage.setItem(HISTORY_KEY, JSON.stringify(next));
  }

  async function onSubmit() {
    setError("");
    setCopied(false);
    setResult(null);

    const inputUrl = String(form.getFieldValue("url") ?? "").trim();
    if (!inputUrl) {
      setError("请输入网页链接");
      return;
    }

    setUrl(inputUrl);
    setLoading(true);
    const controller = new AbortController();
    const timeoutId = setTimeout(() => controller.abort(), CLIENT_REQUEST_TIMEOUT_MS);
    try {
      const response = await fetch("/api/summarize", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ url: inputUrl }),
        signal: controller.signal
      });
      const data = (await response.json()) as SummaryResponse & { error?: string; detail?: string };
      if (!response.ok) {
        throw new Error(data.detail || data.error || "总结失败，请稍后重试");
      }
      setResult(data);
      const nextHistory = [inputUrl, ...history.filter((item) => item !== inputUrl)].slice(0, MAX_HISTORY);
      persistHistory(nextHistory);
    } catch (err) {
      if (err instanceof Error && err.name === "AbortError") {
        setError("请求超时，请检查网络或稍后重试");
      } else {
        setError(err instanceof Error ? err.message : "请求失败，请稍后重试");
      }
    } finally {
      clearTimeout(timeoutId);
      setLoading(false);
    }
  }

  async function copySummary() {
    if (!result) return;
    const text = [`标题：${result.title}`, `总结：${result.summary}`, ...result.bullets.map((b) => `- ${b}`)].join(
      "\n"
    );
    await navigator.clipboard.writeText(text);
    setCopied(true);
    setTimeout(() => setCopied(false), 1500);
  }

  return (
    <ConfigProvider
      theme={{
        token: {
          colorPrimary: "#1677ff",
          borderRadius: 16,
          colorText: "#0f172a",
          colorTextSecondary: "#475569"
        }
      }}
    >
      <Layout style={{ minHeight: "100vh", background: "transparent" }}>
        <Layout.Header
          style={{
            position: "sticky",
            top: 0,
            zIndex: 20,
            height: 72,
            lineHeight: "72px",
            background: "rgba(246, 249, 255, 0.78)",
            backdropFilter: "blur(18px)",
            borderBottom: "1px solid rgba(156, 173, 204, 0.22)"
          }}
        >
          <Flex align="center" justify="space-between" style={{ maxWidth: 1120, margin: "0 auto", height: "100%" }}>
            <Space size={12} align="center">
              <Image
                src="/brand/app-icon.png"
                alt="Web Summarize app icon"
                width={36}
                height={36}
                priority
                style={{ borderRadius: 10, boxShadow: "0 6px 18px rgba(49, 109, 231, 0.22)" }}
              />
              <Typography.Text strong style={{ fontSize: 18, letterSpacing: "-0.03em" }}>
                Web Summarize
              </Typography.Text>
            </Space>
            <Menu
              mode="horizontal"
              selectedKeys={["summarize"]}
              items={menuItems}
              style={{
                flex: 1,
                minWidth: 320,
                justifyContent: "center",
                background: "transparent",
                borderBottom: "none",
                fontWeight: 500
              }}
            />
            <Button type="primary" shape="round" icon={<RocketOutlined />}>
              立即体验
            </Button>
          </Flex>
        </Layout.Header>

        <Layout.Content style={{ padding: "34px 24px 48px" }}>
          <div style={{ maxWidth: 1120, margin: "0 auto" }}>
            <Card
              variant="borderless"
              style={{
                overflow: "hidden",
                borderRadius: 28,
                background: "linear-gradient(135deg, rgba(255,255,255,0.86), rgba(234,241,255,0.7))",
                boxShadow: "0 28px 70px rgba(114, 141, 191, 0.18)"
              }}
            >
              <Row gutter={[32, 28]} align="middle">
                <Col xs={24} md={13}>
                  <Space orientation="vertical" size={16} style={{ width: "100%" }}>
                    <Tag color="blue" icon={<ThunderboltOutlined />}>
                      DeepSeek Powered
                    </Tag>
                    <Typography.Title level={1} style={{ margin: 0, fontSize: 48, lineHeight: 1.14 }}>
                      一键提炼网页关键信息
                    </Typography.Title>
                    <Typography.Paragraph style={{ marginBottom: 0, fontSize: 17, color: "#4b5563" }}>
                      苹果官网风格的阅读体验，把长文压缩为更清晰的结构化摘要。
                    </Typography.Paragraph>

                    <Card
                      variant="borderless"
                      style={{
                        marginTop: 4,
                        borderRadius: 20,
                        background: "rgba(255,255,255,0.82)",
                        boxShadow: "inset 0 0 0 1px rgba(199, 213, 237, 0.45)"
                      }}
                    >
                      <Form form={form} layout="vertical" onFinish={onSubmit}>
                        <Form.Item
                          label="输入网页链接"
                          name="url"
                          rules={[{ required: true, message: "请输入网页链接" }]}
                          style={{ marginBottom: 14 }}
                        >
                          <Input
                            size="large"
                            prefix={<LinkOutlined />}
                            placeholder="https://example.com/article"
                            onChange={(event) => setUrl(event.target.value)}
                          />
                        </Form.Item>
                        <Button type="primary" htmlType="submit" loading={loading} size="large" block>
                          {loading ? "正在提炼中..." : "开始智能总结"}
                        </Button>
                      </Form>
                    </Card>

                    {history.length > 0 && (
                      <Space size={[8, 8]} wrap>
                        {history.map((item) => (
                          <Tag
                            key={item}
                            onClick={() => setUrl(item)}
                            style={{ cursor: "pointer", marginInlineEnd: 0, maxWidth: "100%", overflow: "hidden" }}
                          >
                            {item}
                          </Tag>
                        ))}
                      </Space>
                    )}
                  </Space>
                </Col>

                <Col xs={24} md={11}>
                  <Image
                    src="/brand/hero-realistic.png"
                    className="hero-art"
                    alt="Apple style hero visual"
                    width={1024}
                    height={683}
                    priority
                  />
                </Col>
              </Row>
            </Card>

            {error && (
              <Alert
                showIcon
                type="error"
                style={{ marginTop: 20, borderRadius: 14 }}
                message="请求失败"
                description={error}
              />
            )}

            {hasResult && result && (
              <Card
                title={
                  <Space>
                    <BookOutlined />
                    <span>{result.title}</span>
                  </Space>
                }
                style={{
                  marginTop: 24,
                  borderRadius: 24,
                  border: "1px solid rgba(205, 216, 236, 0.65)",
                  boxShadow: "0 20px 46px rgba(118, 139, 178, 0.14)"
                }}
                extra={
                  <Tag icon={<ClockCircleOutlined />} color="geekblue">
                    预计阅读 {result.readingTime} 分钟
                  </Tag>
                }
              >
                <Typography.Paragraph style={{ marginTop: 6, fontSize: 16, lineHeight: 1.85 }}>
                  {result.summary}
                </Typography.Paragraph>

                <Space orientation="vertical" style={{ width: "100%" }} size={10}>
                  {result.bullets.map((bullet, index) => (
                    <Card key={`${bullet}-${index}`} size="small" style={{ background: "#f7faff", borderRadius: 14 }}>
                      {index + 1}. {bullet}
                    </Card>
                  ))}
                </Space>

                <Flex gap={12} wrap="wrap" style={{ marginTop: 18 }}>
                  <Button href={result.sourceUrl} target="_blank" rel="noreferrer" icon={<LinkOutlined />}>
                    打开原文
                  </Button>
                  <Button type="primary" icon={<CopyOutlined />} onClick={copySummary}>
                    {copied ? "已复制摘要" : "复制摘要"}
                  </Button>
                  {result.cached && <Tag color="green">来自缓存</Tag>}
                </Flex>
              </Card>
            )}

            <Row gutter={[18, 18]} style={{ marginTop: 24 }}>
              {featureItems.map((item) => (
                <Col xs={24} md={8} key={item.title}>
                  <Card
                    style={{
                      height: "100%",
                      borderRadius: 22,
                      background: "rgba(255,255,255,0.68)",
                      border: "1px solid rgba(205, 216, 236, 0.58)",
                      boxShadow: "0 16px 38px rgba(118, 139, 178, 0.1)"
                    }}
                  >
                    <Space size={14} align="start">
                      <span
                        style={{
                          display: "grid",
                          placeItems: "center",
                          width: 42,
                          height: 42,
                          borderRadius: 14,
                          color: "#1677ff",
                          background: "linear-gradient(180deg, #eef5ff, #ffffff)"
                        }}
                      >
                        {item.icon}
                      </span>
                      <Space orientation="vertical" size={4}>
                        <Typography.Text strong style={{ fontSize: 16 }}>
                          {item.title}
                        </Typography.Text>
                        <Typography.Text type="secondary">{item.description}</Typography.Text>
                      </Space>
                    </Space>
                  </Card>
                </Col>
              ))}
            </Row>

            <Typography.Paragraph style={{ textAlign: "center", marginTop: 32, color: "#64748b" }}>
              Designed with Ant Design · Inspired by Apple.com visual language
            </Typography.Paragraph>
          </div>
        </Layout.Content>
      </Layout>
    </ConfigProvider>
  );
}
