'use client';

/**
 * 招采合同 MVP：复用 docx-editor 的 Word 编辑器、Agent 面板和工具调用链路。
 */

import { useEffect, useMemo, useRef, useState } from 'react';
import dynamic from 'next/dynamic';
import { useChat } from '@ai-sdk/react';
import { DefaultChatTransport, lastAssistantMessageIsCompleteWithToolCalls } from 'ai';
import { type DocxEditorRef } from '@eigenpal/docx-editor-react';
import { createEmptyDocument, type Document } from '@eigenpal/docx-editor-core';
import type { Paragraph } from '@eigenpal/docx-editor-core/types/document';
import {
  AgentChatLog,
  AgentComposer,
  AgentSuggestionChip,
  useDocxAgentTools,
  getToolDisplayName,
  type EditorRefLike,
} from '@eigenpal/docx-editor-agents/react';
import { toAgentMessages } from '@eigenpal/docx-editor-agents/ai-sdk/react';

const DocxEditor = dynamic(
  () => import('@eigenpal/docx-editor-react').then((m) => ({ default: m.DocxEditor })),
  {
    ssr: false,
    loading: () => (
      <div
        style={{
          flex: 1,
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          color: '#6b7280',
          fontSize: 13,
        }}
      >
        Loading editor…
      </div>
    ),
  }
);

const CHAT_STORAGE_KEY = 'procurement-contract-agent-chat-v1';
const VERSION_STORAGE_KEY = 'procurement-contract-agent-version-v1';

const procurementCase = {
  projectNo: 'ZC-2026-0612',
  projectName: '智慧园区综合运维平台采购项目',
  purchaser: '江南科创园区管理有限公司',
  supplier: '上海云栈信息科技有限公司',
  amount: '人民币 1,286,000 元',
  duration: '合同签订后 90 日内完成部署、培训和初验',
  warranty: '初验通过后 12 个月免费运维服务',
  payment: ['合同生效后 10 个工作日内支付 30%', '初验通过后支付 60%', '终验通过并提交归档材料后支付 10%'],
  risk: ['付款节点需和验收材料绑定', '需补充数据安全和保密责任', '违约责任目前仅做基础约定'],
};

interface GeneratedDraftParagraph {
  text: string;
  styleId?: string;
}

interface GeneratedContractDraft {
  documentName?: string;
  paragraphs: GeneratedDraftParagraph[];
}

const ALLOWED_STYLE_IDS = new Set(['Title', 'Subtitle', 'Heading1', 'Heading2', 'Normal']);
const MAX_HEX_ID_EXCLUSIVE = 0x7fffffff;

function normalizeStyleId(styleId?: string): string {
  return styleId && ALLOWED_STYLE_IDS.has(styleId) ? styleId : 'Normal';
}

function createHexId(usedIds: Set<string>): string {
  let id = '';
  do {
    id = Math.floor(Math.random() * MAX_HEX_ID_EXCLUSIVE)
      .toString(16)
      .toUpperCase()
      .padStart(8, '0');
  } while (usedIds.has(id));
  usedIds.add(id);
  return id;
}

function createParagraph(text: string, styleId: string, usedIds: Set<string>): Paragraph {
  return {
    type: 'paragraph',
    paraId: createHexId(usedIds),
    textId: createHexId(usedIds),
    formatting: { styleId: normalizeStyleId(styleId) },
    content: [
      {
        type: 'run',
        content: [{ type: 'text', text }],
      },
    ],
  };
}

function createContractDraftDocument(paragraphs: GeneratedDraftParagraph[] = []): Document {
  const doc = createEmptyDocument({
    marginTop: 1080,
    marginBottom: 1080,
    marginLeft: 1260,
    marginRight: 1260,
  });

  const source =
    paragraphs.length > 0
      ? paragraphs
      : [
          { text: '合同初稿待生成', styleId: 'Title' },
          { text: `${procurementCase.projectName}（${procurementCase.projectNo}）`, styleId: 'Subtitle' },
          {
            text: '点击顶部“生成合同初稿”后，将调用 DeepSeek 根据左侧招采信息生成可编辑合同。',
            styleId: 'Normal',
          },
        ];

  const usedIds = new Set<string>();
  doc.package.document.content = source.map((item) =>
    createParagraph(item.text, item.styleId ?? 'Normal', usedIds)
  );

  return doc;
}

export default function Page() {
  const [documentBuffer, setDocumentBuffer] = useState<ArrayBuffer | null>(null);
  const [draftDocument, setDraftDocument] = useState<Document>(() => createContractDraftDocument());
  const [documentName, setDocumentName] = useState(`${procurementCase.projectNo}-合同初稿.docx`);
  const [input, setInput] = useState('');
  const [openError, setOpenError] = useState<string | null>(null);
  const [panelOpen, setPanelOpen] = useState(true);
  const [draftKey, setDraftKey] = useState(0);
  const [versionCount, setVersionCount] = useState(0);
  const [lastSavedAt, setLastSavedAt] = useState<string | null>(null);
  const [messagesRestored, setMessagesRestored] = useState(false);
  const [isCompact, setIsCompact] = useState(false);
  const [isGeneratingDraft, setIsGeneratingDraft] = useState(false);

  const editorRef = useRef<DocxEditorRef>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const { executeToolCall, getContext } = useDocxAgentTools({
    editorRef: editorRef as React.RefObject<EditorRefLike | null>,
    author: '合同助手',
  });

  const chatRef = useRef<{ addToolResult: (args: unknown) => Promise<void> } | null>(null);
  const chat = useChat({
    transport: new DefaultChatTransport({
      api: '/api/chat',
      prepareSendMessagesRequest: ({ messages: msgs }) => ({
        body: { messages: msgs, context: getContext(), procurement: procurementCase },
      }),
    }),
    sendAutomaticallyWhen: lastAssistantMessageIsCompleteWithToolCalls,
    onToolCall: ({ toolCall }) => {
      const result = executeToolCall(
        toolCall.toolName,
        (toolCall.input ?? {}) as Record<string, unknown>
      );
      const output =
        typeof result.data === 'string'
          ? result.data
          : (result.error ?? JSON.stringify(result.data));
      void chatRef.current?.addToolResult({
        tool: toolCall.toolName,
        toolCallId: toolCall.toolCallId,
        output,
      });
    },
  });
  chatRef.current = chat as unknown as typeof chatRef.current;

  const isLoading = chat.status === 'submitted' || chat.status === 'streaming';
  const messages = useMemo(
    () => toAgentMessages(chat.messages, chat.status),
    [chat.messages, chat.status]
  );
  const error = openError ?? (chat.error ? chat.error.message : null);

  function openFile(f: File) {
    if (!f.name.endsWith('.docx')) {
      setOpenError('请选择 .docx 文件');
      return;
    }
    setOpenError(null);
    setDocumentName(f.name);
    f.arrayBuffer().then((buf) => {
      setDocumentBuffer(buf);
      chat.setMessages([]);
      localStorage.removeItem(CHAT_STORAGE_KEY);
    });
  }

  async function generateDraft() {
    setOpenError(null);
    setIsGeneratingDraft(true);

    try {
      const response = await fetch('/api/generate-contract', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ procurement: procurementCase }),
      });

      if (!response.ok) throw new Error(await response.text());

      const draft = (await response.json()) as GeneratedContractDraft;
      setDocumentBuffer(null);
      setDraftDocument(createContractDraftDocument(draft.paragraphs));
      setDocumentName(draft.documentName || `${procurementCase.projectNo}-合同初稿.docx`);
      setDraftKey((value) => value + 1);
      chat.setMessages([]);
      localStorage.removeItem(CHAT_STORAGE_KEY);
    } catch (error) {
      setOpenError(error instanceof Error ? error.message : '合同初稿生成失败');
    } finally {
      setIsGeneratingDraft(false);
    }
  }

  async function saveContractVersion() {
    const buffer = await editorRef.current?.save();
    if (!buffer) return;

    const nextCount = versionCount + 1;
    const now = new Date().toLocaleString('zh-CN', { hour12: false });
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${documentName.replace(/\.docx$/i, '')}-v${nextCount}.docx`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 0);

    setVersionCount(nextCount);
    setLastSavedAt(now);
    localStorage.setItem(
      VERSION_STORAGE_KEY,
      JSON.stringify({ versionCount: nextCount, lastSavedAt: now })
    );
  }

  function clearChat() {
    chat.setMessages([]);
    localStorage.removeItem(CHAT_STORAGE_KEY);
  }

  function sendMessage(overrideText?: string) {
    const text = (overrideText ?? input).trim();
    if (!text || isLoading) return;
    chat.sendMessage({ text });
    if (!overrideText) setInput('');
  }

  useEffect(() => {
    try {
      const savedMessages = localStorage.getItem(CHAT_STORAGE_KEY);
      if (savedMessages) chat.setMessages(JSON.parse(savedMessages));
      const savedVersion = localStorage.getItem(VERSION_STORAGE_KEY);
      if (savedVersion) {
        const parsed = JSON.parse(savedVersion) as {
          versionCount?: number;
          lastSavedAt?: string | null;
        };
        if (typeof parsed.versionCount === 'number') setVersionCount(parsed.versionCount);
        if (typeof parsed.lastSavedAt === 'string') setLastSavedAt(parsed.lastSavedAt);
      }
    } finally {
      setMessagesRestored(true);
    }
    // 只在首次进入页面时恢复本地会话。
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    if (!messagesRestored) return;
    localStorage.setItem(CHAT_STORAGE_KEY, JSON.stringify(chat.messages));
  }, [chat.messages, messagesRestored]);

  useEffect(() => {
    const updateLayout = () => setIsCompact(window.innerWidth < 960);
    updateLayout();
    window.addEventListener('resize', updateLayout);
    return () => window.removeEventListener('resize', updateLayout);
  }, []);

  return (
    <div style={S.layout}>
      <header style={S.header}>
        <div>
          <div style={S.eyebrow}>招采平台合同工作台 MVP</div>
          <h1 style={S.title}>从招采信息生成合同初稿，再由 Agent 驱动 Word 修改</h1>
        </div>
        <div style={S.headerActions}>
          <button style={S.secondaryBtn} onClick={() => fileInputRef.current?.click()}>
            打开 DOCX
          </button>
          <button style={S.secondaryBtn} onClick={saveContractVersion}>
            保存版本
          </button>
          <button style={S.primaryBtn} onClick={() => void generateDraft()} disabled={isGeneratingDraft}>
            {isGeneratingDraft ? '生成中…' : '生成合同初稿'}
          </button>
        </div>
      </header>

      <div style={isCompact ? { ...S.main, ...S.mainCompact } : S.main}>
        <aside style={isCompact ? { ...S.contextPanel, ...S.contextPanelCompact } : S.contextPanel}>
          <div style={S.panelSection}>
            <div style={S.sectionTitle}>招采项目信息</div>
            <dl style={S.metaList}>
              <div style={S.metaItem}>
                <dt>项目编号</dt>
                <dd>{procurementCase.projectNo}</dd>
              </div>
              <div style={S.metaItem}>
                <dt>项目名称</dt>
                <dd>{procurementCase.projectName}</dd>
              </div>
              <div style={S.metaItem}>
                <dt>采购人</dt>
                <dd>{procurementCase.purchaser}</dd>
              </div>
              <div style={S.metaItem}>
                <dt>供应商</dt>
                <dd>{procurementCase.supplier}</dd>
              </div>
              <div style={S.metaItem}>
                <dt>合同金额</dt>
                <dd>{procurementCase.amount}</dd>
              </div>
            </dl>
          </div>

          <div style={S.panelSection}>
            <div style={S.sectionTitle}>生成与复用点</div>
            <div style={S.pipelineItem}>平台数据 → 合同模板 → DOCX 初稿</div>
            <div style={S.pipelineItem}>DocxEditor → Word-like 在线编辑</div>
            <div style={S.pipelineItem}>Agent 工具 → 评论、检索、修订建议</div>
            <div style={S.pipelineItem}>localStorage → MVP 对话状态持久化</div>
          </div>

          <div style={S.panelSection}>
            <div style={S.sectionTitle}>待关注风险</div>
            <ul style={S.riskList}>
              {procurementCase.risk.map((item) => (
                <li key={item}>{item}</li>
              ))}
            </ul>
          </div>

          <div style={S.statusBox}>
            <div>当前文件：{documentName}</div>
            <div>生成状态：{isGeneratingDraft ? 'DeepSeek 生成中' : '就绪'}</div>
            <div>保存版本：v{versionCount}</div>
            <div>最近保存：{lastSavedAt ?? '尚未保存'}</div>
          </div>
        </aside>

        <div style={S.editorWrap}>
          <input
            ref={fileInputRef}
            type="file"
            accept=".docx"
            style={{ display: 'none' }}
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) openFile(f);
              e.target.value = '';
            }}
          />
          <DocxEditor
            ref={editorRef}
            key={documentBuffer ? documentName : `draft-${draftKey}`}
            documentBuffer={documentBuffer ?? undefined}
            document={documentBuffer ? undefined : draftDocument}
            documentName={documentName}
            onDocumentNameChange={setDocumentName}
            showRuler={true}
            showZoomControl={true}
            renderTitleBarRight={() => (
              <div style={S.titleBarActions}>
                <button style={S.ghostBtn} onClick={clearChat}>
                  清空对话
                </button>
                <button style={S.ghostBtn} onClick={() => fileInputRef.current?.click()}>
                  打开 DOCX
                </button>
              </div>
            )}
            agentPanel={{
              open: panelOpen,
              onOpenChange: setPanelOpen,
              title: '合同 Agent',
              minWidth: 340,
              defaultWidth: 420,
              render: () => (
                <>
                  <AgentChatLog
                    messages={messages}
                    loading={isLoading}
                    error={error}
                    humanizeToolName={getToolDisplayName}
                    emptyState={
                      <div style={S.welcomeCard}>
                        <div style={S.welcomeTitle}>合同 Agent 已接入编辑器</div>
                        <p style={S.welcomeBody}>
                          我可以读取当前 Word 内容，并通过工具添加批注、定位条款或提出修订建议。
                        </p>
                        <div style={S.chipStack}>
                          {SUGGESTIONS.map((s) => (
                            <AgentSuggestionChip
                              key={s}
                              label={s}
                              onClick={() => sendMessage(s)}
                              disabled={isLoading}
                            />
                          ))}
                        </div>
                      </div>
                    }
                  />
                  <AgentComposer
                    value={input}
                    onChange={setInput}
                    onSubmit={() => sendMessage()}
                    disabled={isLoading}
                    placeholder="例如：检查付款条款是否完整"
                    footnote="MVP 会保存本地对话；生产环境应接入后端审计与版本库。"
                  />
                </>
              ),
            }}
          />
        </div>
      </div>
    </div>
  );
}

const SUGGESTIONS = [
  '请通读合同，指出 3 个最高优先级风险：每处都加批注，并对原文提出修订建议。',
  '检查付款条款，把缺少验收材料绑定的地方直接提出修订建议，并加一条批注说明原因。',
  '帮我补强数据安全与保密条款，直接修改原文并保留修订痕迹，同时加批注说明风险。',
  '定位违约责任条款，若不够可执行，请直接提出修订建议并加批注。',
];

const S: Record<string, React.CSSProperties> = {
  layout: {
    display: 'grid',
    gridTemplateRows: 'auto minmax(0, 1fr)',
    height: '100vh',
    overflow: 'hidden',
    background: '#f5f7f8',
    color: '#1f2933',
    fontFamily: "'Google Sans', 'Google Sans Text', system-ui, sans-serif",
  },
  header: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    gap: 24,
    padding: '14px 18px',
    background: '#ffffff',
    borderBottom: '1px solid #dde3ea',
  },
  eyebrow: {
    fontSize: 12,
    color: '#4b6b5f',
    fontWeight: 700,
    marginBottom: 4,
  },
  title: {
    margin: 0,
    fontSize: 18,
    lineHeight: 1.3,
    fontWeight: 700,
    letterSpacing: 0,
  },
  headerActions: {
    display: 'flex',
    alignItems: 'center',
    gap: 8,
    flexWrap: 'wrap',
    justifyContent: 'flex-end',
  },
  main: {
    minHeight: 0,
    display: 'grid',
    gridTemplateColumns: '300px minmax(0, 1fr)',
    overflow: 'hidden',
  },
  mainCompact: {
    gridTemplateColumns: '1fr',
    gridTemplateRows: 'auto minmax(0, 1fr)',
  },
  contextPanel: {
    minWidth: 0,
    overflowY: 'auto',
    padding: 14,
    background: '#edf1f3',
    borderRight: '1px solid #d9e0e6',
  },
  contextPanelCompact: {
    maxHeight: 220,
    borderRight: 'none',
    borderBottom: '1px solid #d9e0e6',
  },
  panelSection: {
    padding: 12,
    marginBottom: 12,
    background: '#ffffff',
    border: '1px solid #dce3e8',
    borderRadius: 8,
  },
  sectionTitle: {
    fontSize: 13,
    fontWeight: 700,
    marginBottom: 10,
    color: '#26323b',
  },
  metaList: {
    margin: 0,
    display: 'grid',
    gap: 10,
  },
  metaItem: {
    display: 'grid',
    gap: 2,
  },
  pipelineItem: {
    padding: '8px 0',
    borderTop: '1px solid #edf1f4',
    fontSize: 13,
    lineHeight: 1.45,
    color: '#394650',
  },
  riskList: {
    margin: 0,
    paddingLeft: 18,
    fontSize: 13,
    lineHeight: 1.55,
    color: '#394650',
  },
  statusBox: {
    padding: 12,
    background: '#26323b',
    color: '#f7faf9',
    borderRadius: 8,
    fontSize: 12,
    lineHeight: 1.7,
  },
  editorWrap: {
    flex: 1,
    minWidth: 0,
    overflow: 'hidden',
    display: 'flex',
  },
  titleBarActions: {
    display: 'flex',
    gap: 8,
    alignItems: 'center',
  },
  primaryBtn: {
    padding: '8px 13px',
    fontSize: 13,
    fontWeight: 700,
    color: '#ffffff',
    background: '#2f6f5e',
    border: '1px solid #2f6f5e',
    borderRadius: 6,
    cursor: 'pointer',
    whiteSpace: 'nowrap',
  },
  secondaryBtn: {
    padding: '8px 13px',
    fontSize: 13,
    fontWeight: 600,
    color: '#26323b',
    background: '#ffffff',
    border: '1px solid #cfd8df',
    borderRadius: 6,
    cursor: 'pointer',
    whiteSpace: 'nowrap',
  },
  ghostBtn: {
    padding: '6px 10px',
    fontSize: 13,
    fontWeight: 600,
    color: '#26323b',
    background: '#fff',
    border: '1px solid #dadce0',
    borderRadius: 6,
    cursor: 'pointer',
    fontFamily: "'Google Sans', 'Google Sans Text', system-ui, sans-serif",
    whiteSpace: 'nowrap',
  },
  welcomeCard: {
    background: '#f8faf9',
    border: '1px solid #dce6e1',
    borderRadius: 8,
    padding: '16px 14px',
    fontFamily: "'Google Sans', 'Google Sans Text', system-ui, sans-serif",
    color: '#1f2933',
  },
  welcomeTitle: { fontSize: 14, fontWeight: 700, marginBottom: 6, color: '#26323b' },
  welcomeBody: {
    fontSize: 13,
    color: '#44515b',
    lineHeight: 1.55,
    margin: '0 0 14px',
  },
  chipStack: { display: 'flex', flexDirection: 'column', gap: 8 },
};
