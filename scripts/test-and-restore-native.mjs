import { spawnSync } from "node:child_process";

const npm = process.platform === "win32" ? "npm.cmd" : "npm";

function run(args) {
  return spawnSync(npm, args, { stdio: "inherit" }).status ?? 1;
}

const rebuildNodeStatus = run(["run", "rebuild:node"]);
let testStatus = rebuildNodeStatus;

if (rebuildNodeStatus === 0) {
  testStatus = run(["exec", "--", "vitest", "run"]);
}

const rebuildNativeStatus = run(["run", "rebuild:native"]);
process.exit(testStatus || rebuildNativeStatus);
