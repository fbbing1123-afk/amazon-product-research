// 同时兼容生成弹窗和集合页横幅，只使用当前集合已生成报告的可见入口。
export const REPORT_URL_RE = /^https:\/\/www\.sellersprite\.com\/v3\/custom-market-research\/\d+\/\d+\/?$/;

export async function findGeneratedReportButton(page) {
  for (const selector of ["#content-ext-main", "#seller-sprite-extension-list-market-analysis-alert"]) {
    const scope = page.locator(selector);
    if (!(await scope.count())) continue;
    const text = await scope.innerText().catch(() => "");
    if (!/市场分析报告已生成|报告已生成/.test(text)) continue;
    const buttons = scope.getByText("立即查看", { exact: true });
    for (let index = 0; index < await buttons.count(); index += 1) {
      const button = buttons.nth(index);
      if (await button.isVisible().catch(() => false)) return button;
    }
  }
  return null;
}

export function findReportAfterClick(pages, previousUrls, amazonPage, expectedUrl = null) {
  // 未证明归属的历史报告页不能成为本批结果，避免取到其它产品的三张图。
  return pages.find((page) => REPORT_URL_RE.test(page.url()) && (
    (expectedUrl && page.url() === expectedUrl) || page === amazonPage ||
    !previousUrls.has(page) || previousUrls.get(page) !== page.url()
  ));
}
