// Google Apps Script relay for the 가계부 widget (widget/index.html) and the 투자 포트폴리오 widget (portfolio/index.html).
// It reads Notion tables with the Notion connection key and returns them as JSON:
//   …/exec               → '우리집 가계부' rows
//   …/exec?d=portfolio   → 투자계좌 · 월별 스냅샷(확인 완료) · 보유자산
// Setup: Project Settings → Script properties → NOTION_TOKEN = the Notion connection key (ntn_…),
// then Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone).
// The connection must be added to the 가계부 table and to the 투자포트폴리오 page.
// The deployment address is what opens the data, so keep it private.

const NOTION_VERSION = '2025-09-03';
const DATA_SOURCE_ID = '440e6c0d-f743-818b-b8d0-000bfd86c780'; // 우리집 가계부
const PORTFOLIO = {
  accounts: '444e6c0d-f743-81e7-900b-000bd9f32469',  // 투자계좌
  snapshots: '444e6c0d-f743-81d0-b514-000b0defcd98', // 월별 스냅샷
  holdings: '444e6c0d-f743-8175-bc30-000b9e95a9b6',  // 보유자산
};

function doGet(e) {
  let body;
  try {
    body = e && e.parameter && e.parameter.d === 'portfolio' ? readPortfolio_() : readLedger_();
  } catch (err) {
    body = { error: String((err && err.message) || err).slice(0, 300) };
  }
  return ContentService.createTextOutput(JSON.stringify(body)).setMimeType(ContentService.MimeType.JSON);
}

function queryAll_(dataSourceId) {
  const token = PropertiesService.getScriptProperties().getProperty('NOTION_TOKEN');
  if (!token) throw new Error('스크립트 속성에 NOTION_TOKEN 이 없어요');
  const pages = [];
  let cursor = null;
  do {
    const res = UrlFetchApp.fetch('https://api.notion.com/v1/data_sources/' + dataSourceId + '/query', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token, 'Notion-Version': NOTION_VERSION },
      payload: JSON.stringify(cursor ? { page_size: 100, start_cursor: cursor } : { page_size: 100 }),
      muteHttpExceptions: true,
    });
    if (res.getResponseCode() !== 200) {
      throw new Error('Notion API ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
    }
    const j = JSON.parse(res.getContentText());
    pages.push.apply(pages, j.results);
    cursor = j.has_more ? j.next_cursor : null;
  } while (cursor);
  return pages.filter(p => !p.in_trash && !p.archived);
}

const text_ = v => ((v && (v.title || v.rich_text)) || []).map(t => t.plain_text || '').join('').trim();
const sel_ = v => (v && v.select && v.select.name) || '';

function readLedger_() {
  const people = [], rows = [];
  queryAll_(DATA_SOURCE_ID).forEach(p => {
    const P = p.properties || {};
    const d = ((P['날짜'] && P['날짜'].date && P['날짜'].date.start) || '').slice(0, 10);
    if (!d) return;
    const person = sel_(P['사람']);
    let pi = people.indexOf(person);
    if (pi < 0) pi = people.push(person) - 1;
    rows.push([d, text_(P['시간']), pi, sel_(P['타입']), sel_(P['대분류']) || '미분류', sel_(P['소분류']),
      text_(P['내용']), (P['금액'] && P['금액'].number) || 0, text_(P['결제수단']), p.url || '']);
  });
  return { people: people, rows: rows, fetchedAt: new Date().toISOString() };
}

function readPortfolio_() {
  const num = v => !v ? null : v.type === 'formula' ? (v.formula && v.formula.type === 'number' ? v.formula.number : null) : v.number;
  const day = v => ((v && v.date && v.date.start) || '').slice(0, 10);
  const rel = v => ((v && v.relation) || []).map(r => r.id);
  const accounts = queryAll_(PORTFOLIO.accounts).map(p => ({
    id: p.id, name: text_(p.properties['계좌명']), active: !!(p.properties['사용 중'] && p.properties['사용 중'].checkbox),
  }));
  const snapshots = [];
  queryAll_(PORTFOLIO.snapshots).forEach(p => {
    const P = p.properties || {};
    if (sel_(P['집계 상태']) !== '확인 완료' || !day(P['기준일'])) return;
    snapshots.push({ d: day(P['기준일']), scope: sel_(P['범위']), acc: rel(P['계좌']), begin: num(P['기초자산']), end: num(P['기말자산']),
      net: num(P['순입금']), income: num(P['배당·이자']), pnl: num(P['월손익']), rate: num(P['월수익률']),
      cumPnl: num(P['누적손익']), cumRate: num(P['누적수익률']), realized: num(P['실현손익']) });
  });
  const holdings = [];
  queryAll_(PORTFOLIO.holdings).forEach(p => {
    const P = p.properties || {};
    if (!day(P['기준일'])) return;
    holdings.push({ d: day(P['기준일']), acc: rel(P['계좌'])[0] || '', name: text_(P['종목명']), asset: sel_(P['자산구분']) || '기타', cls: sel_(P['자산군']),
      cur: sel_(P['거래통화']), qty: num(P['수량']), value: num(P['원화평가금액']) || 0, cost: num(P['원화매입원금']),
      pnl: num(P['평가손익']), rate: num(P['평가수익률']) });
  });
  return { accounts: accounts, snapshots: snapshots, holdings: holdings, fetchedAt: new Date().toISOString() };
}
