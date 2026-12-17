#!/usr/bin/env bash
#
# Runs clasp against one of this project's Apps Script environments.
#
#   scripts/clasp-env.sh init <env> <scriptId>   Save an environment's script ID
#   scripts/clasp-env.sh list                    Show the configured environments
#   scripts/clasp-env.sh <env> push              Push local code to <env>
#   scripts/clasp-env.sh <env> <clasp args...>   Any other clasp command, e.g.
#                                                status, pull, open-script, logs
#
# Environments: production, testing, demo.
#
# Each environment's script ID lives in a local, gitignored `.clasp.<env>.json`.
# There is deliberately no `.clasp.json`, so a bare `clasp push` fails instead
# of landing somewhere by accident.
#
# Production pushes are guarded: the working tree must be clean, the commit
# must already be on GitHub, and you must type "production" to confirm. The
# push is made from a `git archive` export of HEAD, so production always
# matches a commit, even if ignored or untracked files are lying around.
# The one difference is that the files in NON_PRODUCTION_FILES are left out.
# Testing and demo push the working copy as-is.
#
# .claspignore limits every push to the app's own top-level files.
#
# `pull` overwrites local files, so it requires a clean working tree for
# every environment.

set -euo pipefail

ENVIRONMENTS="production testing demo"
NON_PRODUCTION_FILES="nkadd_demo_data_local.js nkadd_integration_tests_local.js"
REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"

die() { echo "clasp-env: $*" >&2; exit 1; }

usage() {
  sed -n '3,11p' "${BASH_SOURCE[0]}" | sed 's/^# \{0,1\}//'
  exit "${1:-0}"
}

is_environment() {
  case " $ENVIRONMENTS " in *" $1 "*) return 0 ;; *) return 1 ;; esac
}

project_file() { echo "$REPO_ROOT/.clasp.$1.json"; }

script_id_of() {
  sed -n 's/.*"scriptId"[[:space:]]*:[[:space:]]*"\([^"]*\)".*/\1/p' "$(project_file "$1")"
}

require_project_file() {
  [ -f "$(project_file "$1")" ] ||
    die "no script ID saved for '$1'. Run: scripts/clasp-env.sh init $1 <scriptId>"
}

require_clean_tree() {
  [ -z "$(git -C "$REPO_ROOT" status --porcelain)" ] ||
    die "$1 needs a clean working tree. Commit or stash your changes first."
}

cmd_init() {
  local env="${1:-}" script_id="${2:-}"
  is_environment "$env" || die "unknown environment '$env' (expected: $ENVIRONMENTS)"
  [[ "$script_id" =~ ^[A-Za-z0-9_-]{20,}$ ]] ||
    die "'$script_id' doesn't look like a script ID (Apps Script editor → Project Settings → IDs)"
  printf '{"scriptId":"%s"}\n' "$script_id" > "$(project_file "$env")"
  echo "Saved $env → $script_id"
}

cmd_list() {
  local env
  for env in $ENVIRONMENTS; do
    if [ -f "$(project_file "$env")" ]; then
      printf '%-11s %s\n' "$env" "$(script_id_of "$env")"
    else
      printf '%-11s (not set up: scripts/clasp-env.sh init %s <scriptId>)\n' "$env" "$env"
    fi
  done
}

push_production() {
  local script_id commit branch answer export_dir file
  script_id="$(script_id_of production)"
  require_clean_tree "A production push"

  git -C "$REPO_ROOT" fetch --quiet origin ||
    die "couldn't reach GitHub to confirm this commit has been pushed."
  commit="$(git -C "$REPO_ROOT" rev-parse HEAD)"
  [ -n "$(git -C "$REPO_ROOT" branch -r --contains "$commit")" ] ||
    die "commit ${commit:0:7} isn't on GitHub yet. Push it first, then retry."
  branch="$(git -C "$REPO_ROOT" rev-parse --abbrev-ref HEAD)"

  echo "About to push to PRODUCTION"
  echo "  script:  $script_id"
  echo "  commit:  $(git -C "$REPO_ROOT" log -1 --format='%h %s')"
  echo "  branch:  $branch"
  echo "Agencies get this code the next time they open the trip board."
  echo "Before continuing, name a version of the production spreadsheet"
  echo "(File → Version history → Name current version). See docs/release-checklist.md."
  printf 'Type "production" to continue: '
  read -r answer
  [ "$answer" = "production" ] || die "cancelled; nothing was pushed."

  export_dir="$(mktemp -d)"
  trap "rm -rf '$export_dir'" EXIT
  git -C "$REPO_ROOT" archive "$commit" | tar -x -C "$export_dir"
  for file in $NON_PRODUCTION_FILES; do rm -f "$export_dir/$file"; done
  cp "$(project_file production)" "$export_dir/.clasp.json"
  # --force skips clasp's own manifest prompt; the typed confirmation covers it.
  (cd "$export_dir" && clasp push --force)
  echo "Production now runs ${commit:0:7}."
}

main() {
  local env="${1:-}"
  case "$env" in
    ""|-h|--help|help) usage ;;
    init) shift; cmd_init "$@"; return ;;
    list) cmd_list; return ;;
  esac
  is_environment "$env" || { echo "clasp-env: unknown environment '$env'" >&2; usage 1; }
  shift
  [ $# -gt 0 ] || die "no clasp command given (e.g. scripts/clasp-env.sh $env push)"
  require_project_file "$env"
  command -v clasp >/dev/null || die "clasp isn't installed (npm install -g @google/clasp)."

  case "$1" in
    pull) require_clean_tree "pull" ;;
    push) [ "$env" = production ] && { push_production; return; } ;;
  esac
  clasp -P "$(project_file "$env")" "$@"
}

main "$@"
