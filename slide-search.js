// 🔎 Slide search: keeps `slide-search serve` (the slide-search skill in
// victor-skills-private) up on http://127.0.0.1:55131 while PowerPoint runs, for the
// type-ahead search box. It holds an embedding model in RAM (~1 GB), so, like BiRefNet
// in bg-remove.js, it lives exactly as long as PowerPoint does: `watchPowerPoint()`
// starts it when PowerPoint is running and stops it when PowerPoint quits.
//
// The server is plain HTTP and answers the search box directly; nothing is proxied here.
// It exits by itself when its stdin closes, i.e. also when this server dies.
const { spawn, spawnSync } = require("child_process");
const fs = require("fs");
const os = require("os");
const path = require("path");

const BIN = path.join(os.homedir(), ".local/bin/slide-search");
const LOG = "/tmp/powerpoint-addons-slide-search.log";
const WATCH_MS = 30 * 1000;
// After it exits on its own (port taken, broken env), don't respawn every 30 s.
const RETRY_AFTER_EXIT_MS = 5 * 60 * 1000;

let child = null;
let exitedAt = 0;

function start() {
  if (!fs.existsSync(BIN)) {
    console.error(`🔎 ${BIN} missing — see victor-skills-private/skills/slide-search`);
    exitedAt = Date.now();
    return;
  }
  const log = fs.openSync(LOG, "a");
  const p = spawn(BIN, ["serve", "--exit-on-stdin-eof"], {
    env: { ...process.env, PATH: `/opt/homebrew/bin:${path.dirname(BIN)}:${process.env.PATH || "/usr/bin:/bin"}` },
    stdio: ["pipe", log, log],
  });
  fs.closeSync(log);
  child = p;
  console.log(new Date().toISOString(), `🔎 slide-search serve started (pid ${p.pid})`);
  p.on("exit", (code, signal) => {
    if (child !== p) return;   // stopped by us
    child = null;
    exitedAt = Date.now();
    console.error(new Date().toISOString(), `🔎 slide-search serve exited (${code ?? signal}) — see ${LOG}`);
  });
  p.on("error", (e) => console.error("🔎 could not start slide-search:", e.message));
}

function stop() {
  if (!child) return;
  const p = child;
  child = null;
  p.stdin.end();   // EOF ends it even if the signal stops at the wrapper
  p.kill();
}

function powerPointRunning() {
  return spawnSync("/usr/bin/pgrep", ["-x", "Microsoft PowerPoint"]).status === 0;
}

function watchPowerPoint() {
  const check = () => {
    if (!powerPointRunning()) {
      if (child) {
        console.log(new Date().toISOString(), "🔎 PowerPoint quit, slide-search stopped");
        stop();
      }
    } else if (!child && Date.now() - exitedAt > RETRY_AFTER_EXIT_MS) {
      start();
    }
  };
  check();
  setInterval(check, WATCH_MS).unref();
}

module.exports = { watchPowerPoint, stop };
