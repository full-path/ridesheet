// Checks the guardrails in scripts/clasp-env.sh, using a throwaway repo and a
// fake clasp. Nothing here contacts Google or GitHub.
const test = require("node:test")
const assert = require("node:assert")
const fs = require("node:fs")
const os = require("node:os")
const path = require("node:path")
const {execFileSync, spawnSync} = require("node:child_process")
const {repoRoot} = require("./support/fake-spreadsheet")

function sandbox(t) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "nkadd-clasp-"))
  t.after(() => fs.rmSync(dir, {recursive: true, force: true}))
  const repo = path.join(dir, "repo"), bin = path.join(dir, "bin"), log = path.join(dir, "pushed.txt")
  const git = (...args) => execFileSync("git", ["-C", repo, "-c", "user.name=t", "-c", "user.email=t@example.com",
    "-c", "commit.gpgsign=false", ...args], {stdio: "pipe"})
  fs.mkdirSync(path.join(repo, "scripts"), {recursive: true})
  fs.mkdirSync(bin)
  fs.copyFileSync(path.join(repoRoot, "scripts/clasp-env.sh"), path.join(repo, "scripts/clasp-env.sh"))
  fs.copyFileSync(path.join(repoRoot, ".gitignore"), path.join(repo, ".gitignore"))
  for (const file of ["util.js", "nkadd_demo_data_local.js", "nkadd_integration_tests_local.js"]) fs.writeFileSync(path.join(repo, file), "")
  fs.writeFileSync(path.join(bin, "clasp"), `#!/bin/sh\n{ echo "$*"; ls; } > "${log}"\n`, {mode: 0o755})
  execFileSync("git", ["init", "-q", "--bare", path.join(dir, "origin.git")])
  execFileSync("git", ["init", "-q", repo])
  git("remote", "add", "origin", path.join(dir, "origin.git"))
  git("add", "-A")
  git("commit", "-q", "-m", "first")
  git("push", "-q", "origin", "HEAD")
  const run = (args, input = "") => {
    const result = spawnSync("bash", [path.join(repo, "scripts/clasp-env.sh"), ...args],
      {input, encoding: "utf8", env: {...process.env, PATH: `${bin}:${process.env.PATH}`}})
    return {ok: result.status === 0, output: result.stdout + result.stderr}
  }
  assert.ok(run(["init", "production", "FAKE_SCRIPT_ID_FOR_TESTS"]).ok)
  return {repo, git, run, pushed: () => fs.existsSync(log) ? fs.readFileSync(log, "utf8").split("\n") : null}
}
const push = ["production", "push"]

test("production push: leaves out the demo and test files", t => {
  const s = sandbox(t)
  const result = s.run(push, "production\n")
  assert.ok(result.ok, result.output)
  assert.strictEqual(s.pushed()[0], "push --force")
  assert.deepStrictEqual(s.pushed().filter(name => name.endsWith(".js")), ["util.js"])
})

test("production push: refused without the typed confirmation", t => {
  const s = sandbox(t)
  assert.match(s.run(push, "yes\n").output, /cancelled/)
  assert.strictEqual(s.pushed(), null)
})

test("production push: refused with uncommitted changes", t => {
  const s = sandbox(t)
  fs.writeFileSync(path.join(s.repo, "util.js"), "changed")
  assert.match(s.run(push, "production\n").output, /clean working tree/)
  assert.strictEqual(s.pushed(), null)
})

test("production push: refused when the commit isn't on GitHub", t => {
  const s = sandbox(t)
  s.git("commit", "-q", "--allow-empty", "-m", "second")
  assert.match(s.run(push, "production\n").output, /isn't on GitHub yet/)
  assert.strictEqual(s.pushed(), null)
})

test("an environment that isn't set up, or doesn't exist, is refused", t => {
  const s = sandbox(t)
  assert.match(s.run(["testing", "push"]).output, /no script ID saved/)
  assert.match(s.run(["prod", "push"]).output, /unknown environment/)
  assert.strictEqual(s.pushed(), null)
})
