// The public search protocols are documented by paper-search-pro,
// Chinese-Literature-Skill and cn-med-oa. See the integration credits in README.
const NSSD = 'https://www.ncpssd.cn/searchHandler/search';
const YIIGLE = 'https://www.yiigle.com/apiVue/search/searchList';
const WEIPU = 'https://oa.cqvip.com/dajia-oa-app/api/paperSearchApi';
const CROSSREF = 'https://api.crossref.org/works';
const names = {
  nssd: '国家哲学社会科学文献中心',
  yiigle: '中华医学期刊全文数据库',
  weipu: '维普期刊 OA',
  crossref: 'Crossref',
};
const entities = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' };

function plain(value) {
  if (typeof value !== 'string') return '';
  return value.replace(/<[^>]*>/g, ' ').replace(/&(#\d+|#x[0-9a-f]+|\w+);/gi, (match, key) => {
    if (key[0] !== '#') return entities[key] ?? match;
    const n = key[1]?.toLowerCase() === 'x' ? Number.parseInt(key.slice(2), 16) : Number(key.slice(1));
    return Number.isInteger(n) && n > 0 && n <= 0x10ffff && !(n >= 0xd800 && n <= 0xdfff) ? String.fromCodePoint(n) : match;
  }).replace(/\s+/g, ' ').trim();
}

function yearOf(value) {
  return Number(String(value ?? '').match(/^\d{4}/)?.[0]) || null;
}

function doiOf(value) {
  const doi = plain(value).replace(/^https?:\/\/(?:dx\.)?doi\.org\/|^doi:\s*/i, '').toLowerCase();
  return /^10\.\d{4,9}\/\S+$/i.test(doi) ? doi : null;
}

function doiLink(doi) {
  return doi ? 'https://doi.org/' + doi.split('/').map(encodeURIComponent).join('/') : null;
}

function authorsOf(values) {
  return (Array.isArray(values) ? values : String(values ?? '').split(/[;；]/u))
    .map((part) => plain(part).replace(/\|CAID.*$|\[\d+(?:[,，]\d+)*\]|［\d+］/gu, '').trim())
    .filter(Boolean).join('；');
}

function record(source, row) {
  const abstract = plain(row.abstract);
  const doi = doiOf(row.doi);
  return {
    source, source_name: names[source], source_id: String(row.id ?? ''),
    title: plain(row.title), authors: authorsOf(row.authors), journal: plain(row.journal),
    year: yearOf(row.year), type: 'journal-article', doi, volume: plain(String(row.volume ?? '')),
    issue: plain(String(row.issue ?? '')), pages: plain(String(row.pages ?? '')),
    url: row.url || doiLink(doi), abstract: abstract.slice(0, 2400) || null,
    abstract_truncated: abstract.length > 2400,
  };
}

async function requestJson(fetcher, url, { form, json, headers = {}, signal } = {}) {
  const timeout = AbortSignal.timeout(12000);
  const response = await fetcher(url, {
    method: form || json ? 'POST' : 'GET',
    headers: {
      accept: 'application/json',
      'user-agent': 'Mozilla/5.0 (compatible; Xueshu Academic literature search)',
      ...form && { 'content-type': 'application/x-www-form-urlencoded; charset=UTF-8' },
      ...json && { 'content-type': 'application/json;charset=UTF-8' },
      ...headers,
    },
    body: form ? new URLSearchParams(form) : json ? JSON.stringify(json) : undefined,
    signal: signal ? AbortSignal.any([signal, timeout]) : timeout,
  });
  if (!response.ok) throw new Error(`HTTP ${response.status}`);
  try {
    return await response.json();
  } catch {
    throw new Error('来源没有返回可解析的文献数据');
  }
}

async function searchNssd(fetcher, args, signal) {
  const search = args.query.split(/\s+/u).map((term) => term.replace(/["“”]/gu, '')).filter(Boolean)
    .map((term) => `(IKTE="${term}" OR IKST="${term}" OR IKRK="${term}")`).join(' AND ');
  if (!search) throw new Error('请输入可检索的关键词');
  const json = await requestJson(fetcher, NSSD, {
    form: { search, pageNum: '1', pageSize: String(Math.max(args.limit, 20)), sort: 'date|DESC' },
    headers: { 'x-requested-with': 'XMLHttpRequest', referer: 'https://www.ncpssd.cn/' }, signal,
  });
  if (!json.result || !Array.isArray(json.data?.rows)) throw new Error('来源暂未返回检索结果');
  return json.data.rows.filter((row) => /^(?:中文|外文)期刊文章$/u.test(row.type)).map((row) => {
    const link = new URL('https://www.ncpssd.cn/Literature/articleinfo');
    link.search = new URLSearchParams({ id: row.id, langType: row.type === '外文期刊文章' ? '2' : '1', nav: '1', type: 'journalArticle' });
    return record('nssd', {
      id: row.id, title: row.title, authors: plain(row.creator) || row.creator_first, journal: row.cbw_name,
      year: row.years || row.date, abstract: row.remark, doi: row.doi, url: row.id ? link.href : null,
      volume: row.volumn, issue: row.num, pages: [row.beginpage, row.endpage].filter(Boolean).join('–'),
    });
  });
}

async function searchYiigle(fetcher, args, signal) {
  const json = await requestJson(fetcher, YIIGLE, {
    json: { searchType: 'pt', page: 1, pageSize: Math.max(12, args.limit), queryString: args.query, searchText: args.query, isAggregations: 'N' },
    signal,
  });
  if (json.code !== 200 || !Array.isArray(json.data?.result?.infos)) throw new Error('来源暂未返回检索结果');
  return json.data.result.infos.filter((row) => !['1', 'true'].includes(String(row.isRevoke))).map((row) => record('yiigle', {
    id: row.artId, title: row.artTitle, authors: row.authorNames?.length ? row.authorNames : row.authors,
    journal: row.journalCn, year: row.artPubYear || row.artPubDate, abstract: row.artAbstract,
    doi: row.artDoi, url: row.artId ? `https://rs.yiigle.com/cmaid/${encodeURIComponent(row.artId)}` : null,
    volume: row.vol, issue: row.issue, pages: [row.startPage, row.endPage].filter(Boolean).join('–'),
  }));
}

function compact(value) {
  return value.normalize('NFKC').toLowerCase().replace(/[^\p{L}\p{N}]/gu, '');
}

async function searchWeipu(fetcher, args, signal) {
  const json = await requestJson(fetcher, `${WEIPU}/search`, {
    json: { advancedSearchList: [{ field: 'T', content: args.query, logicalOperator: 'AND' }],
      aggsParams: { C: [], I: [] }, page: 1, size: Math.max(args.limit, 12) },
    headers: { origin: 'https://oa.cqvip.com', referer: 'https://oa.cqvip.com/' }, signal,
  });
  const rows = json.rows ?? json.data?.rows;
  if (!json.success || !Array.isArray(rows)) throw new Error('来源暂未返回检索结果');
  const terms = args.query.split(/\s+/u).map(compact).filter(Boolean);
  return rows.filter((row) => row.type === 1 && !row.isRetraction && !row.isDeprecated).filter((row) => {
    const searchable = compact(`${plain(row.title || row.name)} ${plain(row.abstr)} ${(row.keywordInfo ?? []).map((item) => item?.name ?? item).join(' ')}`);
    return terms.every((term) => searchable.includes(term));
  }).map((row) => record('weipu', {
    id: row.id, title: row.title || row.name, authors: row.authorInfo?.map((item) => item.name) ?? row.firstAuthor?.name,
    journal: row.objectInfo?.name || row.journalInfo?.name, year: row.year || row.pubDate, abstract: row.abstr,
    doi: row.doi, url: row.id ? `https://qikan.cqvip.com/Qikan/Article/Detail?id=${encodeURIComponent(row.id)}` : null,
    volume: row.objectInfo?.vol, issue: row.objectInfo?.num,
  }));
}

async function searchCrossref(fetcher, args, signal) {
  const url = new URL(CROSSREF);
  url.search = new URLSearchParams({
    'query.bibliographic': args.query, rows: String(Math.max(args.limit, 8)),
    filter: `type:journal-article,from-pub-date:${args.since},until-pub-date:${args.until}-12-31${args.with_abstract ? ',has-abstract:true' : ''}`,
  });
  const json = await requestJson(fetcher, url, { signal });
  if (!Array.isArray(json.message?.items)) throw new Error('来源暂未返回检索结果');
  return json.message.items.filter((row) => row.type === 'journal-article').map((row) => record('crossref', {
    id: row.DOI, title: row.title?.[0], authors: row.author?.map((author) => author.name || [author.given, author.family].filter(Boolean).join(' ')),
    journal: row['container-title']?.[0], year: row.published?.['date-parts']?.[0]?.[0] ?? row.issued?.['date-parts']?.[0]?.[0],
    abstract: row.abstract, doi: row.DOI, volume: row.volume, issue: row.issue, pages: row.page,
  }));
}

const sources = { nssd: searchNssd, yiigle: searchYiigle, weipu: searchWeipu, crossref: searchCrossref };

export async function searchLiterature(input, { fetcher = fetch, signal, year = new Date().getFullYear() } = {}) {
  const query = typeof input.query === 'string' ? input.query.trim().replace(/\s+/gu, ' ') : '';
  if (!query || query.length > 180 || !/[\p{L}\p{N}]/u.test(query)) throw new Error('请输入 1 至 180 字的研究关键词。');
  const since = input.since ?? year - 2;
  const until = input.until ?? year;
  const limit = input.limit ?? 8;
  if (!Number.isInteger(since) || !Number.isInteger(until) || since < 1800 || since > until || until > year + 1) throw new Error('请填写有效的起止年份。');
  if (!Number.isInteger(limit) || limit < 1 || limit > 12) throw new Error('每次检索返回 1 至 12 篇文献。');
  const scope = input.scope ?? 'auto';
  if (!['auto', 'social_science', 'medicine', 'international'].includes(scope)) throw new Error('请选择受支持的研究领域。');
  const chosen = (input.sources ?? (scope === 'medicine' ? ['yiigle', 'weipu']
    : scope === 'international' || !/\p{Script=Han}/u.test(query) && scope !== 'social_science' ? ['crossref'] : ['nssd']));
  if (!Array.isArray(chosen) || !chosen.length || chosen.length > 4 || chosen.some((key) => !Object.hasOwn(sources, key))) {
    throw new Error('请选择可用的公开文献来源。');
  }
  const args = { query, since, until, limit, with_abstract: input.with_abstract !== false };
  const batches = await Promise.all([...new Set(chosen)].map(async (key) => {
    try {
      const rows = await sources[key](fetcher, args, signal);
      return { source: key, name: names[key], rows: rows.filter((row) => row.title && row.journal && row.url
        && row.year >= since && row.year <= until && (!args.with_abstract || row.abstract)) };
    } catch (error) {
      if (signal?.aborted) throw error;
      return { source: key, name: names[key], rows: [], error: String(error.message).slice(0, 140) };
    }
  }));
  const papers = [];
  const byIdentity = new Map();
  const ranked = batches.flatMap(({ rows }) => rows.map((row, rank) => ({ row, rank }))).sort((a, b) => a.rank - b.rank);
  for (const { row } of ranked) {
    const identity = `${compact(row.title)}:${compact(row.journal)}:${row.year}`;
    const previous = (row.doi && byIdentity.get(row.doi)) || byIdentity.get(identity);
    if (previous) {
      if (!previous.abstract && row.abstract) Object.assign(previous, row);
      byIdentity.set(identity, previous);
      if (row.doi) byIdentity.set(row.doi, previous);
      continue;
    }
    papers.push(row);
    byIdentity.set(identity, row);
    if (row.doi) byIdentity.set(row.doi, row);
  }
  return {
    query, since, until, with_abstract: args.with_abstract,
    sources: batches.map(({ source, name, rows, error }) => ({ source, name, status: error ? 'unavailable' : 'ok', count: rows.length, ...(error && { error }) })),
    papers: papers.slice(0, limit),
  };
}
