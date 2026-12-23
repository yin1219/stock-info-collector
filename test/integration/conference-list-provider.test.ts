import { describe, expect, it, vi } from 'vitest';
import { createConferenceListProvider, buildLegacyCalendarEvent } from '../../src/providers/conference';
import { loadFixture } from '../support';

const now = () => new Date('2026-12-21T11:00:00.000Z');
async function setup(instant = now) {
  const html = await loadFixture('conferences/mops-conference-list.html');
  const post = vi.fn(async (_url: string, body: { parameters: { year: string } }) => ({ result: {
    url: `https://mopsov.twse.com.tw/mops/web/ajax_t100sb02_1?co_id=4971&year=${body.parameters.year}`,
  } }));
  const get = vi.fn(async (url: string) => new URL(url).searchParams.get('year') === '115' ? html : '<h2>查無資料</h2>');
  return { html, post, get, provider: createConferenceListProvider({ post, get }, { now: instant }) };
}

describe('conference-calendar-sync / complete conference list', () => {
  it('returns both 4971 December sessions even when their presentation PDF is shared', async () => {
    const { provider, post } = await setup();
    const rows = await provider.fetch(['4971']);
    expect(rows).toHaveLength(2);
    expect(rows.map(row => [row.CompId, row.Time, row.Location])).toEqual([
      ['4971', '115/12/22 時間：14 點 0 分', '中信證券-法人座談會'],
      ['4971', '115/12/23 時間：14 點 0 分', '玉山證券'],
    ]);
    expect(rows.every(row => row.SourceUrl.includes('ajax_t100sb02_1'))).toBe(true);
    expect(post).toHaveBeenCalledWith('https://mops.twse.com.tw/mops/api/redirectToOld', expect.objectContaining({ apiName: 'ajax_t100sb02_1' }));
    expect(post.mock.calls.map(([, body]) => body.parameters)).toEqual([
      expect.objectContaining({ co_id: '4971', TYPEK: 'all', year: '115', month: '' }),
      expect.objectContaining({ co_id: '4971', TYPEK: 'all', year: '116', month: '' }),
    ]);
  });

  it('covers different months, next year, and the preceding year during Taipei January', async () => {
    const { provider, post, get, html } = await setup(() => new Date('2026-12-31T16:10:00.000Z'));
    get.mockImplementation(async url => {
      const year = new URL(url).searchParams.get('year')!;
      if (year === '115') return html;
      return html.replaceAll('115/12/22', `${year}/01/03`).replaceAll('115/12/23', `${year}/02/04`);
    });
    const rows = await provider.fetch(['4971']);
    expect(post.mock.calls.map(([, body]) => body.parameters.year)).toEqual(['115', '116', '117']);
    expect(rows).toHaveLength(6);
    expect(rows.some(row => row.Time.startsWith('117/02/04'))).toBe(true);
  });

  it('distinguishes same-day times and removes repeated identical source rows', async () => {
    const { provider, get, html } = await setup();
    const additional = html.replace('115/12/22', '115/12/23').replace('14:00', '10:00');
    get.mockResolvedValueOnce(additional.replace('</tbody>', additional.match(/<tr><td>4971[\s\S]*?<\/tr>/)![0] + '</tbody>'));
    expect((await provider.fetch(['4971'])).map(row => row.Time)).toEqual([
      '115/12/23 時間：10 點 0 分', '115/12/23 時間：14 點 0 分',
    ]);
  });

  it.each(['<html>Request rejected 安全性檢查</html>', '<html>upstream error</html>'])('rejects unknown or blocked HTML instead of reporting zero sessions: %s', async html => {
    const { provider, get } = await setup();
    get.mockResolvedValueOnce(html);
    await expect(provider.fetch(['4971'])).rejects.toThrow(/4971.*列表.*格式/);
  });

  it.each([['115/02/30', '14:00'], ['115/12/22', '25:99']])('keeps malformed date or time %s %s as a per-item failure candidate without discarding good sessions', async (date, time) => {
    const { provider, get, html } = await setup();
    get.mockResolvedValueOnce(html.replace('115/12/22', date).replace('14:00', time));
    const rows = await provider.fetch(['4971']);
    expect(rows).toHaveLength(2);
    expect(rows[0].Time).not.toMatch(/時間：/);
    expect(rows[1].Time).toBe('115/12/23 時間：14 點 0 分');
  });

  it('cannot reinterpret malformed source fields as a valid legacy date', async () => {
    const { provider, get, html } = await setup();
    get.mockResolvedValueOnce(html.replace('115/12/22', '115/12/22 時間：14點0分').replace('14:00', '25:99'));
    const rows = await provider.fetch(['4971']);
    expect(() => buildLegacyCalendarEvent(rows[0])).toThrow(/時間/);
    expect(() => buildLegacyCalendarEvent(rows[1])).not.toThrow();
  });

  it('rejects unexpected company rows, nonstandard ports, credentials, and unrelated redirect paths', async () => {
    const { provider, get, post, html } = await setup();
    get.mockResolvedValueOnce(html.replaceAll('4971', '2330'));
    await expect(provider.fetch(['4971'])).rejects.toThrow(/4971.*公司/);
    for (const url of ['https://mopsov.twse.com.tw:444/mops/web/ajax_t100sb02_1', 'https://user:password@mopsov.twse.com.tw/mops/web/ajax_t100sb02_1', 'https://mopsov.twse.com.tw/unrelated']) {
      post.mockResolvedValueOnce({ result: { url } });
      const count = get.mock.calls.length;
      await expect(provider.fetch(['4971'])).rejects.toThrow(/MOPS/);
      expect(get).toHaveBeenCalledTimes(count);
    }
  });
});
