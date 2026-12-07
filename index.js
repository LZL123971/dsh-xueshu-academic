import { perform } from './lib/workspace.js';
import { searchLiterature } from './lib/literature.js';

export const name = 'xueshu-academic-workspace';
export const inject = ['tools', 'workingDirectory'];

const string = { type: 'string' };
const outlineRow = {
  type: 'object',
  required: ['id', 'title', 'task'],
  properties: { id: string, title: string, task: string },
  additionalProperties: false,
};
const sourceRow = {
  type: 'object',
  required: ['title', 'authors', 'journal', 'year', 'url', 'evidenceType', 'evidence'],
  properties: {
    title: string, authors: string, journal: string, year: string, doi: string, url: string, evidence: string,
    source: string, source_id: string,
    evidenceType: { type: 'string', enum: ['摘要', '全文'] },
  },
  additionalProperties: false,
};

function newestUserText(agent) {
  const message = agent.session.deriveMessages().findLast((item) => item.role === 'user' && item.source?.kind === 'user');
  if (typeof message?.content === 'string') return message.content.trim();
  return (message?.content ?? []).filter((block) => block.type === 'text').map((block) => block.text).join('\n').trim();
}

export function apply(ctx) {
  ctx.tools.register({
    name: 'thesis_literature_search',
    description: '免登录检索已发表期刊的题名、摘要、作者、刊名、年份和来源。中文社科默认国家哲社中心，中文医学选择 medicine 查中华医学期刊及维普 OA，英文查 Crossref。多概念用空格分开。无摘要的记录可用 with_abstract=false 搜为候选；不作正文论据。',
    parameters: {
      type: 'object', required: ['query'], additionalProperties: false,
      properties: {
        query: { type: 'string', description: '主题词或已知题名。多概念用空格分开，例如「数字普惠金融 出口」。' },
        scope: { type: 'string', enum: ['auto', 'social_science', 'medicine', 'international'] },
        sources: { type: 'array', items: { type: 'string', enum: ['nssd', 'yiigle', 'weipu', 'crossref'] } },
        since: { type: 'integer', description: '起始年份，默认覆盖最近三个日历年。' },
        until: { type: 'integer', description: '结束年份，默认当年。' },
        with_abstract: { type: 'boolean', description: '默认 true，只给带可读摘要的记录。' },
        limit: { type: 'integer', description: '结果上限 1 至 12。' },
      },
    },
    output: { schema: { type: 'string' }, render: (_args, value) => [{ type: 'text', text: value }] },
    async execute(input, exec) {
      return JSON.stringify(await searchLiterature(input, { signal: exec.signal }));
    },
  });
  ctx.tools.register({
    name: 'thesis_workspace',
    description: '学术模式的本地论文工作台。查项目、按已确认题目创建 Word、预览提纲及小节、登记核对后的期刊证据、采纳后写入同一 Word。先用 list / status 查询真实状态。用户发送「确认题目：…」「确认提纲」「采纳 节号」是写入凭据。',
    parameters: {
      type: 'object',
      required: ['action'],
      properties: {
        action: { type: 'string', enum: ['list', 'init', 'status', 'propose_outline', 'confirm_outline', 'add_sources', 'preview', 'draft', 'accept', 'format_copy'] },
        project: { type: 'string', description: 'list 或 init 返回的 project 标识' },
        title: string,
        template: { type: 'string', description: '工作区内带独立 {{正文}} 占位段落的可选 .docx 模板' },
        sections: { type: 'array', items: outlineRow },
        plan: { type: 'string', description: '保存研究问题、方法、各章依赖和论证路线' },
        section: { type: 'string', description: '已确认的节编号，例如 1.1.1' },
        revision: { type: 'string', description: '实际等待采纳的 preview 或 draft 版本' },
        paragraphs: { type: 'array', items: string, description: '一节正文，每个元素一个自然段' },
        summary: string,
        sources: { type: 'array', items: sourceRow, description: '已核对的期刊摘要或全文及其证据要点' },
      },
      additionalProperties: false,
    },
    output: {
      schema: { type: 'string' },
      render: (_args, value) => [{ type: 'text', text: value }],
    },
    async execute(input, exec) {
      try {
        if (!exec.agent) throw new Error('请在学术会话中调用。');
        const cwd = await ctx.workingDirectory.ensure(exec.agent, exec.signal);
        const result = await perform(cwd, input, { text: newestUserText(exec.agent), session: String(exec.agent.session.id) });
        return JSON.stringify(result);
      } catch (error) {
        const message = error.code === 'EPERM' || error.code === 'EBUSY'
          ? 'Word 文件可能正在占用。请保存并关闭文档后重试。'
          : error.message;
        throw new Error(message);
      }
    },
  });
}
