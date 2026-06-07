import type { NextConfig } from 'next';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const currentDir = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(currentDir, '../..');

const nextConfig: NextConfig = {
  turbopack: {
    root: repoRoot,
    resolveAlias: {
      '@eigenpal/docx-editor-agents': './packages/agents/dist/index.mjs',
      '@eigenpal/docx-editor-agents/react': './packages/agents/dist/react.mjs',
      '@eigenpal/docx-editor-agents/server': './packages/agents/dist/server.mjs',
      '@eigenpal/docx-editor-agents/ai-sdk/react': './packages/agents/dist/ai-sdk/react.mjs',
      '@eigenpal/docx-editor-agents/ai-sdk/server': './packages/agents/dist/ai-sdk/server.mjs',
      '@eigenpal/docx-editor-core': './packages/core/dist/core.mjs',
      '@eigenpal/docx-editor-react': './packages/react/dist/index.mjs',
    },
  },
  transpilePackages: [
    '@eigenpal/docx-editor-agents',
    '@eigenpal/docx-editor-core',
    '@eigenpal/docx-editor-react',
  ],
};

export default nextConfig;
