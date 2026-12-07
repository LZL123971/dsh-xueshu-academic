import { execFile } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import { lstat, mkdir, readFile, readdir, realpath, rename, rm, writeFile } from 'node:fs/promises';
import { basename, isAbsolute, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { applyOutline, applySection, createWord, inspectSection } from './word.js';

const DIRECTORY = '学术论文';
const FILE = '写作记录.json';
const ID = /^(?:[1-9]\d*(?:\.[1-9]\d*){0,2}|abstract|abstract-en|references|appendix|acknowledgements)$/;
const operations = new Set();
const run = promisify(execFile);
const upstreamFormatter = fileURLToPath(new URL('../vendor/word-docx-writer/word_style.py', import.meta.url));

function clean(value, max, label) {
  if (typeof value !== 'string' || !value.trim() || value.length > max) throw new Error(`${label}需填写，限 ${max} 字符。`);
  return value.trim();
}

async function atomicWrite(path, value) {
  const temporary = `${path}.${randomUUID()}.tmp`;
  try {
    await writeFile(temporary, value, { flag: 'wx' });
    await rename(temporary, path);
  } finally {
    await rm(temporary, { force: true });
  }
}

function safeName(title) {
  const name = title.replace(/[<>:"/\\|?*\u0000-\u001f]/g, ' ').replace(/[ .]+$/g, '').trim().slice(0, 80);
  const reserved = /^(?:CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:\.|$)/i;
  return reserved.test(name) ? `论文 ${name}` : name || '论文';
}

async function checkDirectory(path) {
  const info = await lstat(path);
  if (!info.isDirectory() || info.isSymbolicLink()) throw new Error('论文文件夹须是工作区内的普通目录。');
}

async function readRegular(path, max = 24_000_000) {
  const info = await lstat(path);
  if (!info.isFile() || info.isSymbolicLink() || info.size > max) throw new Error('请选择工作区内尺寸合适的普通文件。');
  return readFile(path);
}

async function templateAt(cwd, file) {
  if (!file) return undefined;
  const actual = await realpath(resolve(cwd, file));
  const location = relative(await realpath(cwd), actual);
  if (!location || location === '..' || location.startsWith(`..${sep}`) || isAbsolute(location) || !/\.docx$/i.test(actual)) {
    throw new Error('请将 Word 模板放到当前工作区后再选择。');
  }
  return readRegular(actual);
}

async function readProject(root, project) {
  if (typeof project !== 'string' || project !== basename(project) || !/-[a-f\d]{10}$/.test(project)) {
    throw new Error('请先查看论文列表，再使用其中的 project 标识。');
  }
  await checkDirectory(root);
  const folder = join(root, project);
  await checkDirectory(folder);
  const state = JSON.parse(await readRegular(join(folder, FILE), 3_000_000));
  if (state.version !== 1 || state.file !== `${safeName(state.title)}.docx`) throw new Error('论文记录的版本或 Word 文件名有误。');
  return { state, folder, word: join(folder, state.file) };
}

function save(folder, state) {
  return atomicWrite(join(folder, FILE), JSON.stringify(state, null, 2) + '\n');
}

function normalizeOutline(value) {
  if (!Array.isArray(value) || !value.length || value.length > 80) throw new Error('提纲须有 1 至 80 节。');
  const sections = [];
  const seen = new Set();
  for (const row of value) {
    const id = clean(row.id, 35, '节编号');
    const title = clean(row.title, 75, '小标题');
    if (!ID.test(id) || seen.has(id)) throw new Error(`重复或无效的小节编号 ${id}`);
    if (/[\p{P}\r\n]/u.test(title)) throw new Error(`标题文字勿加标点，编号单列 ${title}`);
    if (id.includes('.') && !seen.has(id.slice(0, id.lastIndexOf('.')))) throw new Error(`请先列出 ${id} 的上级标题。`);
    seen.add(id);
    sections.push({ id, title, task: clean(row.task, 350, '小节任务') });
  }
  return sections;
}

function normalizeSources(value) {
  if (!Array.isArray(value) || !value.length || value.length > 24) throw new Error('每批可保存 1 至 24 篇期刊证据。');
  return value.map((item) => {
    const url = new URL(clean(item.url, 600, '文献链接'));
    if (!['https:', 'http:'].includes(url.protocol) || url.username || url.password) throw new Error('请使用已核对的原站链接。');
    if (!['摘要', '全文'].includes(item.evidenceType)) throw new Error('写作证据应能核对到摘要或全文。');
    const year = String(item.year ?? '').trim();
    if (!/^\d{4}$/.test(year)) throw new Error('发表年份须使用四位数字。');
    return {
      title: clean(item.title, 280, '题名'), authors: clean(item.authors, 550, '作者'),
      journal: clean(item.journal, 180, '期刊'), year,
      doi: typeof item.doi === 'string' ? item.doi.trim().toLowerCase().replace(/^https?:\/\/doi\.org\//, '') : '',
      url: url.href, evidenceType: item.evidenceType, evidence: clean(item.evidence, 1700, '可核对的文献要点'),
      ...(item.source && { source: clean(item.source, 70, '来源') }),
      ...(item.source_id && { source_id: clean(item.source_id, 200, '来源标识') }),
    };
  });
}

function display(project) {
  const { state, word } = project;
  return {
    title: state.title, word, outline: state.outline, plan: state.plan,
    proposedOutline: Boolean(state.proposed),
    pending: Object.fromEntries(Object.entries(state.drafts).map(([id, draft]) => [id, draft.revision])),
    accepted: state.accepted, sources: state.sources,
    next: state.outline.find(({ id }) => /^\d/.test(id) && !state.accepted[id]
      && !state.outline.some((other) => other.id.startsWith(`${id}.`)))?.id,
  };
}

function sameTitle(message, title) {
  const match = /^(?:确认题目\s*[：:]\s*(.+)|就用《(.+)》)[。！! ]*$/.exec(message);
  return (match?.[1] ?? match?.[2])?.trim().replace(/^《|》$/g, '') === title;
}

function confirmation(message) {
  return /^(?:确认提纲|就这个框架|采纳(?=\s|$)|认可这版|认可这一版)/u.test(message);
}

export async function perform(cwd, args, turn) {
  const root = join(cwd, DIRECTORY);
  if (args.action === 'list') {
    try { await checkDirectory(root); } catch (error) { if (error.code === 'ENOENT') return []; throw error; }
    const entries = await readdir(root, { withFileTypes: true });
    const projects = [];
    for (const entry of entries.filter((item) => item.isDirectory() && /-[a-f\d]{10}$/.test(item.name))) {
      const project = await readProject(root, entry.name);
      projects.push({ project: entry.name, title: project.state.title, word: project.word });
    }
    return projects;
  }
  if (args.action === 'init') {
    const title = clean(args.title, 180, '题目');
    if (!sameTitle(turn.text, title)) throw new Error(`请先确认题目。可发送「确认题目：${title}」。`);
    const suffix = createHash('sha256').update(title).digest('hex').slice(0, 10);
    const id = `${safeName(title)}-${suffix}`;
    try { return { project: id, ...display(await readProject(root, id)) }; }
    catch (error) { if (error.code !== 'ENOENT') throw error; }
    const template = await templateAt(cwd, args.template);
    const bytes = await createWord(title, template);
    const file = `${safeName(title)}.docx`;
    await mkdir(root, { recursive: true });
    await checkDirectory(root);
    const folder = join(root, id);
    await mkdir(folder);
    await writeFile(join(folder, file), bytes, { flag: 'wx' });
    await save(folder, { version: 1, title, file, outline: [], plan: '', proposed: null, sources: [], accepted: {}, drafts: {} });
    return { project: id, word: join(folder, file), template: args.template ?? '内置基础版式' };
  }

  const { state, folder, word } = await readProject(root, args.project);
  if (args.action === 'status') return display({ state, word });
  if (args.action === 'draft') {
    if (!state.drafts[args.section]) throw new Error('该节还没有待采纳草稿。');
    const { revision, paragraphs } = state.drafts[args.section];
    return { revision, paragraphs };
  }
  if (operations.has(folder)) throw new Error('该项目正在更新，请在当前操作完成后重试。');
  operations.add(folder);
  try {
    // Reload after locking so another request cannot save a stale revision.
    const { state } = await readProject(root, args.project);
    switch (args.action) {
      case 'propose_outline': {
        if (confirmation(turn.text)) throw new Error('本轮为确认操作，请采用已经预览的提纲。');
        if (Object.keys(state.accepted).length) throw new Error('这个项目已有采纳正文。请沿用现有提纲，避免改变章节定位。');
        state.proposed = { sections: normalizeOutline(args.sections), plan: clean(args.plan, 1800, '全文方案'), session: turn.session };
        await save(folder, state);
        return { sections: state.proposed.sections, nextMessage: '确认提纲' };
      }
      case 'confirm_outline': {
        if (!/^(?:确认提纲|就这个框架)[。！! ]*$/.test(turn.text)) throw new Error('本轮用户需发送「确认提纲」。');
        if (!state.proposed || state.proposed.session !== turn.session) throw new Error('请先在当前会话预览提纲。');
        await atomicWrite(word, await applyOutline(await readRegular(word), state.proposed.sections));
        state.outline = state.proposed.sections;
        state.plan = state.proposed.plan;
        state.proposed = null;
        state.drafts = {};
        await save(folder, state);
        return { word, sections: state.outline.length };
      }
      case 'add_sources': {
        for (const item of normalizeSources(args.sources)) {
          const previous = state.sources.find((source) => (item.doi && source.doi === item.doi) || source.url === item.url);
          if (!previous) state.sources.push({ id: state.sources.length + 1, ...item });
        }
        await save(folder, state);
        return state.sources.map(({ id, title, url }) => ({ id, title, url }));
      }
      case 'preview': {
        if (confirmation(turn.text)) throw new Error('本轮为确认操作，请沿用已经预览的草稿。');
        const id = clean(args.section, 35, '小节编号');
        if (!state.outline.some((section) => section.id === id)) throw new Error('请先确认提纲并选择其中一节。');
        if (!Array.isArray(args.paragraphs) || !args.paragraphs.length || args.paragraphs.length > 30) {
          throw new Error('每次预览提交 1 至 30 段正文。');
        }
        const paragraphs = args.paragraphs.map((p) => clean(p, 3000, '文段'));
        if (paragraphs.join('').length > 6500 || paragraphs.some((p) => /[\r\n]/u.test(p))) {
          throw new Error('请逐段提交本小节，每段独立，总字数不要超过 6500 字符。');
        }
        for (const match of paragraphs.join(' ').matchAll(/\[(\d+)\]/g)) {
          if (!state.sources.some((item) => item.id === Number(match[1]))) throw new Error(`引文 ${match[0]} 尚无核对记录。`);
        }
        const revision = randomUUID().slice(0, 12);
        state.drafts[id] = {
          revision, paragraphs, summary: clean(args.summary, 450, '小节简要记录'), session: turn.session,
          wordSignature: await inspectSection(await readRegular(word), state.outline, id),
        };
        await save(folder, state);
        return { section: id, revision, nextMessage: `采纳 ${id}` };
      }
      case 'accept': {
        const id = clean(args.section, 35, '小节编号');
        const command = /^(?:采纳|认可这版|认可这一版)\s+([\w.-]+)(?:\s+([a-f\d-]+))?[。！! ]*$/.exec(turn.text);
        if (command?.[1] !== id) throw new Error(`本轮用户需发送「采纳 ${id}」。`);
        const draft = state.drafts[id];
        if (!draft && args.revision && state.accepted[id]?.revision === args.revision) return { word, section: id, alreadySaved: true };
        if (!draft || draft.revision !== args.revision) throw new Error('草稿版本已变化，请先查看最新预览。');
        if (turn.session !== draft.session && command[2] !== draft.revision) {
          throw new Error(`草稿来自另一会话。核对草稿后请发送「采纳 ${id} ${draft.revision}」。`);
        }
        await atomicWrite(word, await applySection(await readRegular(word), state.outline, id, draft));
        state.accepted[id] = { revision: draft.revision, summary: draft.summary };
        delete state.drafts[id];
        await save(folder, state);
        return { word, section: id, saved: true };
      }
      case 'format_copy': {
        if (!/^生成通用排版副本[。！! ]*$/.test(turn.text)) throw new Error('请用户先发送「生成通用排版副本」。');
        const copy = join(folder, `${safeName(state.title)} 通用排版 ${randomUUID().slice(0, 8)}.docx`);
        const bytes = await readRegular(word);
        await writeFile(copy, bytes, { flag: 'wx' });
        try {
          await run('python', [upstreamFormatter, copy, '--method', 'ooxml', '--no-runs'], {
            timeout: 40_000, windowsHide: true, env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
          });
          return { word: copy, source: word, formatter: 'word-docx-writer' };
        } catch (error) {
          await rm(copy, { force: true });
          if (error.code === 'ENOENT') throw new Error('通用排版工具需要 PATH 中的 Python。论文原稿已保留。');
          throw new Error(`通用排版未完成。 ${String(error.stderr || error.message).slice(0, 500)}`);
        }
      }
      default: throw new Error('找不到该学术工作台操作。');
    }
  } finally {
    operations.delete(folder);
  }
}
