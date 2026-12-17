import { Utils } from '../utils/Utils';

describe('Utils.fixedNumber', () => {
    it('不足位数时前面补0', () => {
        expect(Utils.fixedNumber(5, 2)).toBe('05');
        expect(Utils.fixedNumber(7, 4)).toBe('0007');
    });

    it('位数刚好时原样输出', () => {
        expect(Utils.fixedNumber(12, 2)).toBe('12');
        expect(Utils.fixedNumber(2024, 4)).toBe('2024');
    });

    it('超过目标长度时截取末尾', () => {
        expect(Utils.fixedNumber(12345, 3)).toBe('345');
    });
});

describe('Utils.dateFormat', () => {
    it('格式化为 yyyy-MM-dd HH:mm:ss', () => {
        const date = new Date(2024, 0, 2, 3, 4, 5);
        expect(Utils.dateFormat(date)).toBe('2024-01-02 03:04:05');
    });

    it('月份与日期个位数时补0', () => {
        const date = new Date(2026, 8, 9, 10, 11, 12);
        expect(Utils.dateFormat(date)).toBe('2026-09-09 10:11:12');
    });
});
