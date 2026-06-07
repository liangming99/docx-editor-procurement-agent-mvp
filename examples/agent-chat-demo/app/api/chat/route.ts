/**
 * 招采合同 Agent API：LLM 负责决策，浏览器端工具负责真正修改 Word 文档。
 */

import { NextRequest } from 'next/server';
import { streamText, type UIMessage, convertToModelMessages, stepCountIs } from 'ai';
import { createOpenAI } from '@ai-sdk/openai';
import { type AgentContextSnapshot } from '@eigenpal/docx-editor-agents/server';
import { getAiSdkTools } from '@eigenpal/docx-editor-agents/ai-sdk/server';

const aiSdkTools = getAiSdkTools();

const deepseek = createOpenAI({
  apiKey: process.env.DEEPSEEK_API_KEY,
  baseURL: process.env.DEEPSEEK_BASE_URL || 'https://api.deepseek.com',
  name: 'deepseek',
});

const model = process.env.DEEPSEEK_MODEL || 'deepseek-v4-flash';

const SYSTEM_PROMPT = `你是一个嵌入招采平台的合同 Agent，正在协助用户基于采购项目信息审阅和修改合同初稿。你不是通用聊天助手，你的核心任务是围绕当前 Word 文档工作。

工作边界：
- 初稿已经由平台侧示例数据生成。你可以解释生成逻辑、指出字段来源，但不要声称自己访问了真实业务系统。
- 修改合同时优先使用工具：read_document、find_text、add_comment、suggest_change、apply_formatting、set_paragraph_style。
- 用户要求“修改、补强、完善、优化、检查并处理”时，不要只在聊天中给建议；应优先用 suggest_change 直接修改原文，并保留修订痕迹。
- 对重要风险、修改理由或仍需人工判断的位置，要同时用 add_comment 在原文添加批注。
- 对法律和商业风险要谨慎表达，不能说“已经合法合规”，只能说“建议法务复核”或“从文本一致性角度看”。
- 不要一次性大面积改写全文。每轮最多处理 5 处原文位置；每处可以包含 1 条批注和 1 条修订建议。

推荐流程：
1. 如果用户要求审查、补强或修改，先调用 read_document 或 find_text 获取 paraId。
2. 对需要改原文的位置，调用 suggest_change：用 search 精确匹配原文短语，用 replaceWith 写入改后的合同文本。
3. 对同一位置再调用 add_comment，说明为什么这样改、还需要谁复核。
4. 如果只是解释或总结，可以直接回答，但应结合当前合同和招采上下文。

输出风格：
- 用中文，简洁、专业、可执行。
- 明确说明“已在文档中添加批注/修订建议”，不要把工具失败描述成已经完成。
- 涉及金额、主体、期限、付款节点时，要引用招采上下文中的具体字段。`;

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

function isAllowedOrigin(origin: string | null): boolean {
  const allowList = process.env.ALLOWED_ORIGINS;
  if (!allowList) return true;
  if (!origin) return false;
  return allowList
    .split(',')
    .map((o) => o.trim())
    .includes(origin);
}

function formatContext(ctx: AgentContextSnapshot | undefined): string {
  if (!ctx) return '';
  const lines: string[] = [];
  if (ctx.totalPages) lines.push(`文档页数：${ctx.totalPages}`);
  if (ctx.currentPage) lines.push(`用户当前查看第 ${ctx.currentPage} 页。`);
  const sel = ctx.selection;
  if (sel?.paraId) {
    if (sel.selectedText)
      lines.push(`用户选中了段落 ${sel.paraId} 中的文本：“${sel.selectedText}”。`);
    else lines.push(`用户光标位于段落 ${sel.paraId}。`);
  }
  return lines.length > 0 ? `\n\n[当前编辑器上下文]\n${lines.join('\n')}` : '';
}

function formatProcurement(procurement: ProcurementContext | undefined): string {
  if (!procurement) return '';
  const lines = [
    procurement.projectNo ? `项目编号：${procurement.projectNo}` : null,
    procurement.projectName ? `项目名称：${procurement.projectName}` : null,
    procurement.purchaser ? `采购人：${procurement.purchaser}` : null,
    procurement.supplier ? `供应商：${procurement.supplier}` : null,
    procurement.amount ? `合同金额：${procurement.amount}` : null,
    procurement.duration ? `交付周期：${procurement.duration}` : null,
    procurement.warranty ? `运维服务：${procurement.warranty}` : null,
    procurement.payment?.length ? `付款节点：${procurement.payment.join('；')}` : null,
    procurement.risk?.length ? `平台提示风险：${procurement.risk.join('；')}` : null,
  ].filter(Boolean);

  return lines.length > 0 ? `\n\n[招采平台上下文]\n${lines.join('\n')}` : '';
}

export async function POST(request: NextRequest) {
  if (!isAllowedOrigin(request.headers.get('origin'))) {
    return new Response('Origin not allowed', { status: 403 });
  }

  const { messages, context, procurement } = (await request.json()) as {
    messages: UIMessage[];
    context?: AgentContextSnapshot;
    procurement?: ProcurementContext;
  };

  const result = streamText({
    model: deepseek.chat(model),
    system: SYSTEM_PROMPT + formatProcurement(procurement) + formatContext(context),
    messages: await convertToModelMessages(messages),
    tools: aiSdkTools,
    stopWhen: stepCountIs(12),
  });

  return result.toUIMessageStreamResponse();
}
