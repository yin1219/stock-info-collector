import * as cheerio from 'cheerio';

export interface ListedConference {
  CompId: string; CompName: string; Time: string; Location: string; Content: string;
}

const headings = ['公司代號', '公司名稱', '召開法人說明會日期', '召開法人說明會時間', '召開法人說明會地點', '法人說明會擇要訊息'];
const compact = (value: string) => value.replace(/\s+/g, '');

function sourceTime(date: string, time: string, year: string): string {
  const match = /^(\d{2,3})\/(\d{1,2})\/(\d{1,2})$/.exec(compact(date));
  const clock = /^(\d{1,2}):(\d{2})$/.exec(compact(time));
  if (match && clock) {
    const [, rocYear, month, day] = match;
    const [, hour, minute] = clock;
    const checked = new Date(Date.UTC(Number(rocYear) + 1911, Number(month) - 1, Number(day)));
    if (rocYear === year && checked.getUTCFullYear() === Number(rocYear) + 1911
      && checked.getUTCMonth() === Number(month) - 1 && checked.getUTCDate() === Number(day)
      && Number(hour) < 24 && Number(minute) < 60) {
      return `${compact(date)} 時間：${Number(hour)} 點 ${Number(minute)} 分`;
    }
  }
  // The sync service reports an individual invalid-time result and keeps the good rows.
  return '來源日期時間無效';
}

export function parseConferenceListHtml(html: string, stockCode: string, year: string): ListedConference[] {
  const $ = cheerio.load(html);
  $('script, style').remove();
  const tables = $('table').filter((_, table) => $(table).find('tr').toArray().some(row => {
    if ($(row).closest('table')[0] !== table) return false;
    const cells = $(row).children('th').map((__, cell) => compact($(cell).text())).get();
    return headings.every((heading, i) => cells[i] === heading);
  }));
  if (!tables.length) {
    const text = compact($('body').text());
    if (!/RequestRejected|AccessDenied|安全性|系統忙碌/i.test(text)
      && (/^查無(?:資料|符合條件之資料)[。！!！]?$/.test(text)
        || $('h2').toArray().some(node => /^查無(?:資料|符合條件之資料)[。！!]?$/u.test(compact($(node).text()))))) return [];
    throw new Error(`法說會 ${stockCode} 列表回應格式無效`);
  }
  const conferences: ListedConference[] = [];
  tables.each((_, table) => {
    $(table).find('tr').each((__, row) => {
      if ($(row).closest('table')[0] !== table || $(row).children('th').length) return;
      const cells = $(row).children('td').map((___, cell) => $(cell).text().replace(/\s+/g, ' ').trim()).get();
      if (!cells.length || cells.length === 1 && /^查無(?:資料|符合條件之資料)[。！!]?$/u.test(compact(cells[0]))) return;
      if (cells.length < 6 || !/^\d{4,6}$/.test(cells[0])) throw new Error(`法說會 ${stockCode} 列表資料列格式無效`);
      if (cells[0] !== stockCode) throw new Error(`法說會 ${stockCode} 列表公司代號不符`);
      conferences.push({ CompId: cells[0], CompName: cells[1], Time: sourceTime(cells[2], cells[3], year), Location: cells[4], Content: cells[5] });
    });
  });
  return conferences;
}
