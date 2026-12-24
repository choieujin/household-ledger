// Google Apps Script relay for the 가계부 widget (widget/index.html).
// It reads the Notion '우리집 가계부' table with the Notion connection key and returns the rows as JSON.
// Setup: Project Settings → Script properties → NOTION_TOKEN = the Notion connection key (ntn_…),
// then Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone).
// The deployment address is what opens the data, so keep it private.

const NOTION_VERSION = '2025-09-03';
const DATA_SOURCE_ID = '440e6c0d-f743-818b-b8d0-000bfd86c780'; // 우리집 가계부

function doGet() {
  let body;
  try {
    body = readLedger_();
  } catch (err) {
    body = { error: String((err && err.message) || err).slice(0, 300) };
  }
  return ContentService.createTextOutput(JSON.stringify(body)).setMimeType(ContentService.MimeType.JSON);
}

function readLedger_() {
  const token = PropertiesService.getScriptProperties().getProperty('NOTION_TOKEN');
  if (!token) throw new Error('스크립트 속성에 NOTION_TOKEN 이 없어요');
  const pages = [];
  let cursor = null;
  do {
    const res = UrlFetchApp.fetch('https://api.notion.com/v1/data_sources/' + DATA_SOURCE_ID + '/query', {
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

  const text = v => ((v && (v.title || v.rich_text)) || []).map(t => t.plain_text || '').join('').trim();
  const sel = v => (v && v.select && v.select.name) || '';
  const people = [], rows = [];
  pages.forEach(p => {
    if (p.in_trash || p.archived) return;
    const P = p.properties || {};
    const d = ((P['날짜'] && P['날짜'].date && P['날짜'].date.start) || '').slice(0, 10);
    if (!d) return;
    const person = sel(P['사람']);
    let pi = people.indexOf(person);
    if (pi < 0) pi = people.push(person) - 1;
    rows.push([d, text(P['시간']), pi, sel(P['타입']), sel(P['대분류']) || '미분류', sel(P['소분류']),
      text(P['내용']), (P['금액'] && P['금액'].number) || 0, text(P['결제수단']), p.url || '']);
  });
  return { people: people, rows: rows, fetchedAt: new Date().toISOString() };
}
