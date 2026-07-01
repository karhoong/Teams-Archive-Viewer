import { spawnSync } from "node:child_process";

class CommandError extends Error {
  constructor(label, status, detail) {
    super(
      `${label} failed with exit code ${status}.${detail ? ` ${detail}` : ""}`,
    );
    this.status = status;
  }
}

function npmInvocation(args) {
  if (process.env.npm_execpath) {
    return {
      command: process.execPath,
      args: [process.env.npm_execpath, ...args],
      options: {},
    };
  }

  return {
    command: process.platform === "win32" ? "npm.cmd" : "npm",
    args,
    options: { shell: process.platform === "win32" },
  };
}

function run(label, args) {
  console.log(`\n> ${label}`);
  const invocation = npmInvocation(args);
  const result = spawnSync(invocation.command, invocation.args, {
    stdio: "inherit",
    ...invocation.options,
  });
  const status = result.status ?? 1;
  if (result.error) {
    throw new CommandError(label, status, result.error.message);
  }
  if (status !== 0) {
    throw new CommandError(label, status);
  }
}

function currentArchFlag() {
  if (process.arch === "arm64") {
    return "--arm64";
  }
  if (process.arch === "x64") {
    return "--x64";
  }
  throw new Error(`Unsupported architecture for packaging: ${process.arch}`);
}

function builder(args) {
  run(`electron-builder ${args.join(" ")}`, [
    "exec",
    "--",
    "electron-builder",
    ...args,
    "--publish",
    "never",
  ]);
}

let exitStatus = 0;

try {
  run("npm run build", ["run", "build"]);

  const archFlag = currentArchFlag();

  if (process.platform === "darwin") {
    builder(["--mac", archFlag]);
    console.log(
      "\nPackaged macOS for the current machine architecture. Build Windows artifacts on Windows so better-sqlite3 is rebuilt for the correct native platform.",
    );
  } else if (process.platform === "win32") {
    if (process.arch === "x64") {
      builder(["--win", "zip", "nsis", archFlag]);
    } else {
      builder(["--win", "zip", archFlag]);
    }
  } else if (process.platform === "linux") {
    builder(["--linux", archFlag]);
  } else {
    throw new Error(`Unsupported platform for packaging: ${process.platform}`);
  }
} catch (error) {
  exitStatus = error.status ?? 1;
  console.error(`\n${error.message}`);
} finally {
  try {
    run("npm run rebuild:native", ["run", "rebuild:native"]);
  } catch (error) {
    exitStatus = exitStatus || error.status || 1;
    console.error(`\n${error.message}`);
  }
}

process.exit(exitStatus);
