import fs from 'node:fs/promises';

// 图表货币与采集、链接读取同一份站点配置。
const sites = JSON.parse(await fs.readFile(new URL('../../../../resources/asin_collection_sites.json', import.meta.url), 'utf8')).sites;
const symbols = [...new Set([...Object.values(sites).map(site => site.currency_symbol), '￥'])].sort((a, b) => b.length - a.length);
const tokens = [...new Set([...symbols, ...Object.values(sites).map(site => site.currency_code), 'US$'])].sort((a, b) => b.length - a.length);

export function num(value, fallback = 0) {
  if (value === null || value === undefined || value === '' || typeof value === 'boolean') return fallback;
  let text = String(value).normalize('NFKC').trim();
  for (const token of tokens) {
    if (text.startsWith(token)) text = text.slice(token.length).trim();
    if (text.endsWith(token)) text = text.slice(0, -token.length).trim();
  }
  text = text.replace(/[%\s]/g, '');
  if (text.includes(',') && text.lastIndexOf(',') > text.lastIndexOf('.') && /,\d{1,2}$/.test(text)) {
    text = text.replace(/\./g, '').replace(',', '.');
  } else {
    text = text.replace(/,/g, '');
  }
  const parsed = Number(text);
  return text && Number.isFinite(parsed) ? parsed : fallback;
}

export function inferCurrencySymbol(records) {
  for (const row of records) {
    for (const key of Object.keys(row)) {
      const symbol = symbols.find(value => String(key).endsWith(`(${value})`));
      if (symbol && (String(key).includes('价格') || String(key).includes('销售额'))) return symbol;
    }
  }
  return '$';
}
