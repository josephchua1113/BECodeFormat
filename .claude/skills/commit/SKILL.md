---
name: commit
description: Commit the changes in the BECodeFormat repo and push them to GitHub, keeping local folder paths and generated Excel files out. Use whenever asked to commit, push, or save the code; a commit is always pushed too.
---

# Commit and push to GitHub

This skill lives in the repo it is for, at `.claude/skills/commit/`. The remote is `origin` (GitHub over SSH) and the branch is `main`. Run every command from the repo's top folder.

"Commit" always means commit and push, and asking for it is the approval for both. Don't ask again unless a step below says to stop. Skip the push only if the user says not to push.

## Where to run

Run git on the user's own computer, where the repo and its SSH key are. In a cloud session, use a session on their device (Remote Control) for the repo's folder. Don't clone the repo elsewhere or copy keys or tokens off the computer.

## 1. Look at the state

```bash
cd "$(git rev-parse --show-toplevel)"
git status --short --branch
git fetch origin
git rev-list --left-right --count '@{u}...HEAD'   # behind, ahead
git diff --stat HEAD
```

- Behind only: run `git merge --ff-only '@{u}'`. If git refuses, stop and explain.
- Behind and ahead: stop, show both sets of commits, and ask how to combine them.
- Nothing changed and nothing ahead: say so and finish. Nothing changed but ahead: go to step 5.
- A merge or rebase in progress, or a detached HEAD: stop and explain.

## 2. Keep local files out

Make sure `.gitignore` has these lines. Add only the missing ones and include the file in the commit:

```
.venv/
__pycache__/
code_mapping_*.xlsx
~$*.xlsx
.env
.claude/settings.local.json
```

`code_mapping_<date>_<time>.xlsx` is what `code_mapper.py` writes. It lists the classes and endpoints of the scanned repository, so it is never committed.

## 3. Test

If a `.py` file changed, run `.venv/bin/python -m unittest test_code_mapper` (or `python3` if there is no `.venv`).

- Tests fail: stop, show which failed, and ask before committing.
- Tests can't start because a package is missing: continue, and say in the report that they weren't run.

## 4. Stage and commit

Read the diff. Then stage, and swap the staged copy's two folder settings for the placeholders. The user's file on disk keeps its real folders:

```bash
git add -A
tmp="$(git rev-parse --git-dir)/clean_mapper.py"
git show :code_mapper.py \
  | sed -E -e 's#^(REPOSITORY_FOLDER *= *).*#\1r"C:\\path\\to\\your\\repository"#' \
           -e 's#^(OUTPUT_FOLDER *= *).*#\1r"C:\\path\\to\\output"#' \
  > "$tmp"
blob=$(git hash-object -w "$tmp")
mode=$(git ls-files -s code_mapper.py | cut -d' ' -f1)
git update-index --cacheinfo "$mode,$blob,code_mapper.py"
rm "$tmp"
git diff --cached --name-status
```

Check the list of staged files. Unstage (`git restore --staged <file>`) and mention anything that looks like a secret, a mapping result or an unrelated large file. If nothing is left to commit, don't make an empty commit.

Commit with one short line saying what changed, based on the diff, such as `Read the validator from @CommandHandler`. Use the user's wording if they gave a message.

```bash
git commit -m "<message>"
```

## 5. Check for local folders, then push

This checks every commit about to be pushed:

```bash
if ! commits=$(git log -p '@{u}..HEAD' -- code_mapper.py); then echo "STOP: could not read the commits"
elif printf '%s\n' "$commits" | grep -E '^\+(REPOSITORY_FOLDER|OUTPUT_FOLDER) *=' | grep -qvF 'r"C:\path\to\'; then echo "STOP: a local folder is in a commit"
else echo "OK: only placeholder folders"; fi
```

Only on `OK`:

```bash
git push origin HEAD
```

- `STOP`: don't push. Explain which case it is and ask. Removing a folder from an unpushed commit rewrites that commit, so get a yes first.
- Rejected because the remote moved: go back to step 1.
- `Permission denied (publickey)` or a passphrase prompt: the commit is safe locally. Ask the user to unlock or add their SSH key, then push again.

Never use `--force` or `--no-verify`, and never change the remote URL or git identity.

## 6. Report

Confirm with `git status --short --branch`, then give the commit message, short hash, files included, test result, and whether the push succeeded. If the user has real folders set, `code_mapper.py` will still show as modified. That is expected: it is their local settings, which were left out on purpose.
