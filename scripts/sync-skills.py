#!/usr/bin/env python3
"""Check and sync vendored agent skills against upstream Git repositories.

Uses only the Python standard library and `git`.
"""

from __future__ import annotations

import argparse
from collections import defaultdict
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import shutil
import stat
import subprocess
import sys
import tempfile

IGNORED_DIR_NAMES = {"__pycache__", ".git"}
IGNORED_FILE_NAMES = {".DS_Store"}
IGNORED_SUFFIXES = (".pyc", ".pyo")

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_LOCKFILE = REPO_ROOT / "skills-lock.json"


def run_git(args: list[str], cwd: Path | None = None) -> str:
    result = subprocess.run(
        ["git", *args],
        cwd=str(cwd) if cwd else None,
        check=True,
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    return result.stdout.strip()


def should_ignore_file(rel_path: Path) -> bool:
    if any(part in IGNORED_DIR_NAMES for part in rel_path.parts):
        return True
    if rel_path.name in IGNORED_FILE_NAMES:
        return True
    if rel_path.name.endswith(IGNORED_SUFFIXES):
        return True
    return False


def compute_content_hash(directory: Path) -> str:
    """Compute a deterministic SHA-256 hash over a skill directory."""
    hasher = hashlib.sha256()
    entries: list[Path] = []
    for root, dirs, files in os.walk(directory):
        dirs[:] = sorted(d for d in dirs if d not in IGNORED_DIR_NAMES)
        root_path = Path(root)
        for name in sorted(files):
            full_path = root_path / name
            rel_path = full_path.relative_to(directory)
            if should_ignore_file(rel_path):
                continue
            entries.append(rel_path)

    for rel_path in sorted(entries, key=lambda p: p.as_posix()):
        full_path = directory / rel_path
        rel_str = rel_path.as_posix()
        st = os.lstat(full_path)
        if stat.S_ISLNK(st.st_mode):
            target = os.readlink(full_path)
            hasher.update(f"L\0{rel_str}\0{target}\n".encode("utf-8"))
        elif stat.S_ISREG(st.st_mode):
            data = full_path.read_bytes()
            hasher.update(f"F\0{rel_str}\0{len(data)}\0".encode("utf-8"))
            hasher.update(data)
            hasher.update(b"\n")
    return f"sha256:{hasher.hexdigest()}"


def clone_upstream_paths(repo: str, ref: str, paths: list[str], dest: Path) -> tuple[str, dict[str, str]]:
    """Shallow sparse-clone only the requested paths from an upstream repo."""
    run_git(
        [
            "clone",
            "-c",
            "core.autocrlf=false",
            "--depth",
            "1",
            "--filter=blob:none",
            "--sparse",
            "--no-checkout",
            "--branch",
            ref,
            repo,
            str(dest),
        ]
    )
    run_git(["sparse-checkout", "set", "--cone", *paths], cwd=dest)
    run_git(["checkout", "HEAD"], cwd=dest)
    commit = run_git(["rev-parse", "HEAD"], cwd=dest)
    tree_shas = {}
    for p in paths:
        tree_shas[p] = run_git(["rev-parse", f"HEAD:{p}"], cwd=dest)
    return commit, tree_shas


def replace_directory(src: Path, dst: Path) -> None:
    if dst.exists():
        shutil.rmtree(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copytree(src, dst, symlinks=True)


def now_utc_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def load_lockfile(path: Path) -> dict:
    with path.open("r", encoding="utf-8") as fh:
        return json.load(fh)


def save_lockfile(path: Path, data: dict) -> None:
    with path.open("w", encoding="utf-8", newline="\n") as fh:
        json.dump(data, fh, indent=2, sort_keys=False)
        fh.write("\n")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Check and sync vendored agent skills from upstream Git repos."
    )
    parser.add_argument(
        "--lockfile",
        type=Path,
        default=DEFAULT_LOCKFILE,
        help="Path to skills-lock.json (default: repo root skills-lock.json).",
    )
    parser.add_argument(
        "--check",
        action="store_true",
        help="Dry-run: check for upstream updates and local drift without modifying files.",
    )
    parser.add_argument(
        "--skill",
        nargs="+",
        dest="skills",
        help="Only check/sync the specified skill name(s).",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Overwrite locally modified skills during sync.",
    )
    parser.add_argument(
        "--ref",
        help="Temporarily override the upstream branch/tag for this run.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    lockfile_path = args.lockfile.resolve()
    if not lockfile_path.exists():
        print(f"ERROR: lockfile not found: {lockfile_path}", file=sys.stderr)
        return 2

    lock = load_lockfile(lockfile_path)
    skills_dir = lockfile_path.parent / lock.get("skillsDir", ".agents/skills")
    all_skills: dict[str, dict] = lock.get("skills", {})

    if args.skills:
        unknown = [name for name in args.skills if name not in all_skills]
        if unknown:
            print(f"ERROR: unknown skill(s) in lockfile: {', '.join(unknown)}", file=sys.stderr)
            return 2
        selected_names = args.skills
    else:
        selected_names = sorted(all_skills.keys())

    if not selected_names:
        print("No skills configured in lockfile.")
        return 0

    grouped: dict[tuple[str, str], list[str]] = defaultdict(list)
    for name in selected_names:
        entry = all_skills[name]
        ref = args.ref or entry.get("ref", "main")
        grouped[(entry["repo"], ref)].append(name)

    has_updates_or_drift = False
    has_conflicts = False
    lock_changed = False

    with tempfile.TemporaryDirectory(prefix="sync-skills-") as tmp_root:
        tmp_path = Path(tmp_root)
        for idx, ((repo, ref), names) in enumerate(grouped.items()):
            upstream_paths = [all_skills[name]["path"] for name in names]
            clone_dir = tmp_path / f"upstream-{idx}"
            print(f"Fetching {repo}@{ref} ({len(names)} skill(s))...")
            try:
                commit, tree_shas = clone_upstream_paths(repo, ref, upstream_paths, clone_dir)
            except subprocess.CalledProcessError as exc:
                print(f"ERROR: git failed for {repo}@{ref}:\n{exc.stderr.strip()}", file=sys.stderr)
                return 2

            for name in names:
                entry = all_skills[name]
                rel_upstream_path = entry["path"]
                upstream_dir = clone_dir / rel_upstream_path
                local_dir = skills_dir / name

                if not upstream_dir.exists():
                    print(f"  [ERROR] {name}: upstream path not found: {rel_upstream_path}", file=sys.stderr)
                    return 2

                upstream_tree = tree_shas[rel_upstream_path]
                upstream_hash = compute_content_hash(upstream_dir)
                recorded_tree = entry.get("treeSha")
                recorded_hash = entry.get("contentHash")

                local_exists = local_dir.exists()
                local_hash = compute_content_hash(local_dir) if local_exists else None
                locally_modified = local_exists and recorded_hash is not None and local_hash != recorded_hash
                upstream_changed = (recorded_tree != upstream_tree) or (recorded_hash != upstream_hash)

                if not local_exists:
                    has_updates_or_drift = True
                    if args.check:
                        print(f"  [MISSING] {name}: not installed locally (upstream {commit[:12]})")
                        continue
                    replace_directory(upstream_dir, local_dir)
                    entry["commit"] = commit
                    entry["treeSha"] = upstream_tree
                    entry["contentHash"] = upstream_hash
                    entry["syncedAt"] = now_utc_iso()
                    lock_changed = True
                    print(f"  [INSTALLED] {name} @ {commit[:12]}")
                elif not upstream_changed and not locally_modified:
                    print(f"  [UP-TO-DATE] {name} @ {entry.get('commit', '')[:12]}")
                elif locally_modified and not args.force:
                    has_updates_or_drift = True
                    has_conflicts = True
                    status = "DRIFT+UPDATE" if upstream_changed else "LOCAL-DRIFT"
                    print(
                        f"  [{status}] {name}: local files differ from lockfile; "
                        "skipping (re-run with --force to overwrite)"
                    )
                elif upstream_changed or (locally_modified and args.force):
                    has_updates_or_drift = True
                    if args.check:
                        label = "LOCAL-DRIFT" if (locally_modified and not upstream_changed) else "UPDATE"
                        print(
                            f"  [{label}] {name}: {entry.get('commit', '')[:12]} -> {commit[:12]}"
                        )
                        continue
                    replace_directory(upstream_dir, local_dir)
                    entry["commit"] = commit
                    entry["treeSha"] = upstream_tree
                    entry["contentHash"] = upstream_hash
                    entry["syncedAt"] = now_utc_iso()
                    lock_changed = True
                    print(f"  [SYNCED] {name} @ {commit[:12]}")

    if lock_changed and not args.check:
        save_lockfile(lockfile_path, lock)
        try:
            display_path = lockfile_path.relative_to(REPO_ROOT)
        except ValueError:
            display_path = lockfile_path
        print(f"Updated {display_path}")

    if args.check and has_updates_or_drift:
        return 1
    if has_conflicts and not args.force:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
