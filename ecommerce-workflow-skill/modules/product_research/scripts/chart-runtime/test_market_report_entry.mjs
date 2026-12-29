// 使用隔离页面对象验证两种报告入口及历史报告排除，不连接任何浏览器。
import test from "node:test";
import assert from "node:assert/strict";
import { findGeneratedReportButton, findReportAfterClick } from "./market_report_entry.mjs";

function scope(visible, text, buttons = []) {
  return {
    count: async () => 1,
    isVisible: async () => visible,
    innerText: async () => text,
    getByText: () => ({ count: async () => buttons.length, nth: (index) => buttons[index] }),
  };
}

test("隐藏弹窗之后仍能读取集合页已生成横幅", async () => {
  const button = { isVisible: async () => true };
  const scopes = {
    "#content-ext-main": scope(false, "市场分析报告已生成", [{ isVisible: async () => false }]),
    "#seller-sprite-extension-list-market-analysis-alert": scope(true, "市场分析报告已生成，您可以立即查看", [button]),
  };
  assert.equal(await findGeneratedReportButton({ locator: (selector) => scopes[selector] }), button);
});

test("零高度宿主中的可见按钮仍可使用", async () => {
  const button = { isVisible: async () => true };
  const current = scope(false, "市场分析报告已生成", [button]);
  assert.equal(await findGeneratedReportButton({ locator: () => current }), button);
});

test("可见生成弹窗优先并跳过隐藏的同名按钮", async () => {
  const button = { isVisible: async () => true };
  const current = scope(true, "市场分析报告已生成", [{ isVisible: async () => false }, button]);
  assert.equal(await findGeneratedReportButton({ locator: () => current }), button);
});

test("推广立即查看不能冒充本批报告入口", async () => {
  const current = scope(true, "查看其它报告", [{ isVisible: async () => true }]);
  assert.equal(await findGeneratedReportButton({ locator: () => current }), null);
});

test("历史其它产品报告不能抢占新报告", () => {
  const amazon = { url: () => "https://www.amazon.com/s?rh=current" };
  const old = { url: () => "https://www.sellersprite.com/v3/custom-market-research/1/123" };
  const fresh = { url: () => "https://www.sellersprite.com/v3/custom-market-research/1/456" };
  const previous = new Map([[amazon, amazon.url()], [old, old.url()]]);
  assert.equal(findReportAfterClick([amazon, old], previous, amazon), undefined);
  assert.equal(findReportAfterClick([old, fresh, amazon], previous, amazon), fresh);
  assert.equal(findReportAfterClick([old, amazon], previous, amazon, old.url()), old);
});
