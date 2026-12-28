import fs from "node:fs";
import { fileURLToPath } from "node:url";
import { execFileSync } from "node:child_process";

const configPath = fileURLToPath(new URL("../../.workflow-state/sellersprite/browser-config.json", import.meta.url));

export function getDebuggerAddress() {
  // 只使用启动器记录的端口，缺少记录时停止连接。
  if (!fs.existsSync(configPath)) throw new Error("缺少项目浏览器配置，请先运行项目浏览器启动器");
  const config = JSON.parse(fs.readFileSync(configPath, "utf8").replace(/^\uFEFF/, ""));
  const address = config.cdp_url || config.debugger_address;
  const value = config.port ?? (address ? new URL(address.includes("://") ? address : `http://${address}`).port : null);
  const port = Number(value);
  if (typeof value === "boolean" || !/^\d+$/.test(String(value)) || !Number.isInteger(port) || port < 1 || port > 65535) {
    throw new Error(`项目浏览器端口记录无效，请重新运行浏览器启动器：${configPath}`);
  }
  return `127.0.0.1:${port}`;
}

export function getCdpUrl() {
  return `http://${getDebuggerAddress()}`;
}

export function assertProjectBrowser(endpoint) {
  // 所有入口共用同一进程身份门禁，不修改或关闭任何浏览器。
  const guard = fileURLToPath(new URL("../../scripts/assert_project_browser.ps1", import.meta.url));
  try {
    execFileSync("powershell.exe", ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
      "-File", guard, "-ConfigPath", configPath, "-Endpoint", endpoint], { timeout: 20000, stdio: "pipe", windowsHide: true });
  } catch {
    throw new Error("项目浏览器身份核验失败，连接已阻止，请重新运行项目启动器");
  }
  return endpoint;
}
