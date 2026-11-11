import { describe, expect, it } from 'vitest';
import { defaultEmailSettings, validateEmailSettings, isAfterHours } from '../../src/domain/after-hours-email';

describe('after-hours email settings', () => {
  it('defaults old users to disabled and rejects malformed or ambiguous intervals', () => {
    expect(defaultEmailSettings).toEqual({ enabled: false, start: '18:00', end: '09:00' });
    for (const value of [null, {}, { enabled: 'yes', start: '18:00', end: '09:00' },
      { enabled: true, start: '24:00', end: '09:00' }, { enabled: true, start: '18:00', end: '18:00' }]) {
      expect(() => validateEmailSettings(value)).toThrow('下班時段');
    }
  });
  it.each([['17:59', false], ['18:00', true], ['23:59', true], ['00:00', true], ['08:59', true], ['09:00', false]])
    ('uses Taipei overnight inclusive start and exclusive end at %s', (time, expected) => {
      expect(isAfterHours(new Date(`2026-11-10T${time}:00+08:00`), { ...defaultEmailSettings, enabled: true })).toBe(expected);
    });
  it('handles daytime windows, disabled settings and UTC inputs', () => {
    const settings = { enabled: true, start: '09:00', end: '18:00' };
    expect(isAfterHours(new Date('2026-11-10T01:00:00Z'), settings)).toBe(true);
    expect(isAfterHours(new Date('2026-11-10T10:00:00Z'), settings)).toBe(false);
    expect(isAfterHours(new Date('2026-11-10T01:00:00Z'), { ...settings, enabled: false })).toBe(false);
  });
});
