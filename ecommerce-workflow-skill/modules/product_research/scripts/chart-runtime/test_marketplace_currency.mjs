import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import { num, inferCurrencySymbol } from './marketplace_currency.mjs';

test('全部站点的图表沿用本币表头', async () => {
  const sites = JSON.parse(await fs.readFile(new URL('../../../../resources/asin_collection_sites.json', import.meta.url), 'utf8')).sites;
  for (const site of Object.values(sites)) {
    assert.equal(inferCurrencySymbol([{ [`价格(${site.currency_symbol})`]: 1299 }]), site.currency_symbol);
    assert.equal(num(`${site.currency_symbol}1,299`), 1299);
  }
});

test('支持日本、欧洲、印度和巴西价格格式', () => {
  for (const [value, expected] of [['￥12,990',12990], ['1.299,95 €',1299.95], ['₹1,29,999.00',129999], ['R$1.299,95',1299.95], ['CA$19.99',19.99]]) {
    assert.equal(num(value), expected);
  }
});

test('未知和范围金额保留缺失状态', () => {
  for (const value of [null, undefined, '', '--', '600+', '10-20', Infinity, false]) assert.equal(num(value, null), null);
});
