/**
 * 合同初稿生成 API：用招采平台上下文调用 DeepSeek 生成可编辑的段落结构。
 */

import { NextRequest } from 'next/server';

interface ProcurementContext {
  projectNo?: string;
  projectName?: string;
  purchaser?: string;
  supplier?: string;
  amount?: string;
  duration?: string;
  warranty?: string;
  payment?: string[];
  risk?: string[];
}

interface DraftParagraph {
  text: string;
  styleId: string;
}

interface DraftResponse {
  documentName?: string;
  paragraphs: DraftParagraph[];
}

function isAllowedOrigin(origin: string | null): boolean {
  const allowList = process.env.ALLOWED_ORIGINS;
  if (!allowList) return true;
  if (!origin) return false;
  return allowList
    .split(',')
    .map((o) => o.trim())
    .includes(origin);
}

function extractJson(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    const start = text.indexOf('{');
    const end = text.lastIndexOf('}');
    if (start < 0 || end <= start) throw new Error('模型未返回 JSON 对象');
    return JSON.parse(text.slice(start, end + 1));
  }
}

function normalizeDraft(value: unknown): DraftResponse {
  if (!value || typeof value !== 'object') throw new Error('合同初稿结构为空');

  const raw = value as { documentName?: unknown; paragraphs?: unknown };
  if (!Array.isArray(raw.paragraphs)) throw new Error('合同初稿缺少 paragraphs');

  const paragraphs = raw.paragraphs
    .map((item) => {
      if (!item || typeof item !== 'object') return null;
      const para = item as { text?: unknown; styleId?: unknown };
      if (typeof para.text !== 'string' || !para.text.trim()) return null;
      return {
        text: para.text.trim(),
        styleId: typeof para.styleId === 'string' ? para.styleId : 'Normal',
      };
    })
    .filter((item): item is DraftParagraph => item !== null);

  if (paragraphs.length < 8) throw new Error('合同初稿段落过少');

  return {
    documentName: typeof raw.documentName === 'string' ? raw.documentName : undefined,
    paragraphs,
  };
}

export async function POST(request: NextRequest) {
  if (!isAllowedOrigin(request.headers.get('origin'))) {
    return new Response('Origin not allowed', { status: 403 });
  }

  const apiKey = process.env.DEEPSEEK_API_KEY;
  if (!apiKey) return new Response('Missing DEEPSEEK_API_KEY', { status: 500 });

  const { procurement } = (await request.json()) as { procurement?: ProcurementContext };
  const model = process.env.DEEPSEEK_MODEL || 'deepseek-v4-flash';
  const baseURL = (process.env.DEEPSEEK_BASE_URL || 'https://api.deepseek.com').replace(/\/$/, '');

  const response = await fetch(`${baseURL}/chat/completions`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${apiKey}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      model,
      temperature: 0.2,
      response_format: { type: 'json_object' },
      messages: [
        {
          role: 'system',
          content:
            '你是招采平台里的合同初稿生成服务。只返回 JSON 对象，不要 Markdown。styleId 只能使用 Title、Subtitle、Heading1、Heading2、Normal。',
        },
        {
          role: 'user',
          content: `请基于以下招采项目信息生成一份中文采购合同初稿。要求 18 到 28 个段落，覆盖合同主体、项目范围、合同价款及支付、交付验收、运维服务、数据安全与保密、违约责任、争议解决和复核提示。返回格式为 {"documentName":"文件名.docx","paragraphs":[{"styleId":"Title","text":"标题"}]}。\n\n招采项目信息：\n${JSON.stringify(procurement, null, 2)}`,
        },
      ],
    }),
  });

  if (!response.ok) {
    const errorText = await response.text();
    return new Response(`DeepSeek generation failed: ${errorText.slice(0, 500)}`, {
      status: 502,
    });
  }

  const data = (await response.json()) as {
    choices?: Array<{ message?: { content?: string } }>;
  };
  const text = data.choices?.[0]?.message?.content;
  if (!text) return new Response('DeepSeek returned empty content', { status: 502 });

  try {
    return Response.json(normalizeDraft(extractJson(text)));
  } catch (error) {
    return new Response(error instanceof Error ? error.message : 'Invalid contract draft', {
      status: 502,
    });
  }
}
