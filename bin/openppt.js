#!/usr/bin/env node
"use strict";

const { spawnSync } = require("child_process");
const fs = require("fs");
const os = require("os");
const path = require("path");

const PKG_ROOT = path.resolve(__dirname, "..");
const VENV_DIR = process.env.OPENPPT_VENV || path.join(os.homedir(), ".openppt", "venv");
const IS_WIN = process.platform === "win32";
const VENV_PY = IS_WIN
  ? path.join(VENV_DIR, "Scripts", "python.exe")
  : path.join(VENV_DIR, "bin", "python");

function findSystemPython() {
  for (const cmd of IS_WIN ? ["py", "python", "python3"] : ["python3", "python"]) {
    const args = cmd === "py" ? ["-3", "-c", "import sys; print(sys.version_info >= (3, 9))"] : ["-c", "import sys; print(sys.version_info >= (3, 9))"];
    const r = spawnSync(cmd, args, { encoding: "utf-8" });
    if (r.status === 0 && (r.stdout || "").trim() === "True") {
      return cmd === "py" ? ["py", "-3"] : [cmd];
    }
  }
  console.error("[openppt] Python 3.9+ is required but was not found on PATH.");
  process.exit(1);
}

function ensureVenv(forceReinstall = false) {
  const hasPkg =
    fs.existsSync(VENV_PY) &&
    spawnSync(VENV_PY, ["-c", "import openppt"], { stdio: "ignore" }).status === 0;
  if (hasPkg && !forceReinstall) return;

  const sysPy = findSystemPython();
  if (!fs.existsSync(VENV_PY)) {
    fs.mkdirSync(path.dirname(VENV_DIR), { recursive: true });
    console.error(`[openppt] Creating isolated Python environment at ${VENV_DIR} ...`);
    const mk = spawnSync(sysPy[0], [...sysPy.slice(1), "-m", "venv", VENV_DIR], { stdio: "inherit" });
    if (mk.status !== 0) process.exit(mk.status || 1);
  }
  console.error("[openppt] Installing pure-Python openppt engine (4 lightweight packages) ...");
  const inst = spawnSync(VENV_PY, ["-m", "pip", "install", "--quiet", "--upgrade", PKG_ROOT], { stdio: "inherit" });
  if (inst.status !== 0) process.exit(inst.status || 1);
}

function installSkillLink() {
  const srcSkill = path.join(PKG_ROOT, "skills", "open-ppt");
  const dstDir = path.join(os.homedir(), ".agents", "skills");
  const dstLink = path.join(dstDir, "open-ppt");
  fs.mkdirSync(dstDir, { recursive: true });
  if (fs.existsSync(dstLink)) {
    console.log(`[openppt] Skill already present at ${dstLink}`);
    return;
  }
  fs.symlinkSync(srcSkill, dstLink, IS_WIN ? "junction" : "dir");
  console.log(`[openppt] Linked Agent Skill -> ${dstLink}`);
}

const args = process.argv.slice(2);
if (args[0] === "setup") {
  ensureVenv(true);
  installSkillLink();
  console.log(`[openppt] Ready! Run: openppt serve --open`);
  process.exit(0);
}

ensureVenv(false);
const run = spawnSync(VENV_PY, ["-m", "openppt", ...args], { stdio: "inherit" });
process.exit(run.status === null ? 1 : run.status);
