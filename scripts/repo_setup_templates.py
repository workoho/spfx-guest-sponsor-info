#!/usr/bin/env python3
"""Tell whether the templates this repository copied have moved on.

Copy this into the repository as `scripts/repo_setup_templates.py`. It keeps
`.repo-setup-templates-lock.json` at the root: one entry per file that started as a copy of
a template, naming the template and the git blob it was copied from.

    python3 scripts/repo_setup_templates.py --check             # silent and 0 when nothing moved
    python3 scripts/repo_setup_templates.py --record            # record copies that already follow
    python3 scripts/repo_setup_templates.py --record COPY       # a conflict resolved by hand
    python3 scripts/repo_setup_templates.py --add COPY TEMPLATE # record a copy just made
    python3 scripts/repo_setup_templates.py --diff COPY         # what changed in the template
    python3 scripts/repo_setup_templates.py --update COPY       # three-way merge into the copy
    python3 scripts/repo_setup_templates.py --decline COPY --reason "…"

The blob id is the whole mechanism. It says whether the template changed, and
it is the address of the version the copy started from, which is what makes a
three-way merge possible: a copy is adapted on purpose, so comparing it to the
template directly would report every repository as out of date forever.

The comparison runs against the repository the templates come from, through
`gh`, because the installed plugin may itself be behind. `--source DIR` reads a
plugin directory or a checkout instead, and `--check` then needs no network.
`--diff` and `--update` also need the version a copy started from: a checkout
has it in its history, an installed plugin does not, and then it comes from `gh`.

A copy that already carries the template's change — a bot raised a pin in
the template and in the copy in one commit — is nothing to merge, only to
record: `--check` says so and still exits 0, `--record` writes the lock. That
holds for an adapted copy too, as long as the template only raised pins.

A merge that conflicts leaves the copy as it is and writes the marked result
beside it as `<copy>.conflict`, so a tool that reads the copy keeps working
while a person resolves it.

Exit codes: 0 nothing to do, 1 something moved or a merge left conflicts,
2 a usage or lock error, 3 the source could not be read.

Standard library only, so it runs wherever Python 3 does.
"""

import argparse
import base64
import difflib
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path, PurePosixPath

LOCK = ".repo-setup-templates-lock.json"
DEFAULT_REPOSITORY = "workoho/agents"
DEFAULT_REF = "main"

# Everything below reaches a command line or a URL, and the lock is a committed
# file anybody can edit, so each value is held to a shape before it is used.
# Neither half may be dots alone: `../..` would climb out of `repos/` in the
# endpoint and send the request, with the caller's token, somewhere else.
REPOSITORY_RE = re.compile(r"^(?!\.+/)[A-Za-z0-9_.-]+/(?!\.+$)[A-Za-z0-9_.-]+$")
# A ref never holds `..` in git, and in the endpoint it would climb like a
# repository of dots does.
REF_RE = re.compile(r"^(?!.*\.\.)[A-Za-z0-9_.][A-Za-z0-9_./-]*$")
BLOB_RE = re.compile(r"^[0-9a-f]{40}([0-9a-f]{24})?$")


def git(*arguments):
    """Run git with no repository inherited from the environment.

    Inside a git hook, GIT_DIR and GIT_INDEX_FILE point at the repository being
    committed to, and they outrank `-C`: a git started from there acts on that
    repository whatever directory it was sent to.
    """
    clean = {k: v for k, v in os.environ.items() if not k.startswith("GIT_")}
    return subprocess.run(
        ["git", *arguments], capture_output=True, check=False, env=clean
    )


class Problem(Exception):
    """A usage or lock error: exit 2."""


class Unreachable(Exception):
    """The source of the templates could not be read: exit 3."""


def blob_id(data):
    """The id git gives this content, without needing git."""
    header = b"blob %d\0" % len(data)
    return hashlib.sha1(header + data, usedforsecurity=False).hexdigest()


def same(data, blob):
    """Whether `data` is `blob`, also when a checkout turned LF into CRLF."""
    return blob_id(data) == blob or blob_id(data.replace(b"\r\n", b"\n")) == blob


def relative(path, what):
    """A path that stays inside the tree it is relative to, in POSIX form."""
    pure = PurePosixPath(str(path).replace("\\", "/"))
    if pure.is_absolute() or ".." in pure.parts or not pure.parts:
        raise Problem(f"{what} must be a relative path inside the tree: {path}")
    return pure.as_posix()


class GitHubSource:
    """The repository the templates live in, read through `gh`.

    `skills_tree` in decision-records' `decisions.py` makes the same call with
    the same guard; the two scripts are copied apart, so a fix goes in both.
    """

    def __init__(self, repository, ref):
        self.repository, self.ref = repository, ref
        self.name = f"{repository}@{ref}"
        self._tree = None

    def _gh(self, *arguments):
        try:
            done = subprocess.run(
                ["gh", "api", *arguments], capture_output=True, check=False
            )
        except FileNotFoundError:
            raise Unreachable("gh is not installed") from None
        if done.returncode != 0:
            reason = done.stderr.decode("utf-8", "replace").strip().splitlines()
            raise Unreachable(reason[-1] if reason else "gh api failed")
        return done.stdout

    def tree(self):
        if self._tree is None:
            answer = json.loads(
                self._gh(f"repos/{self.repository}/git/trees/{self.ref}?recursive=1")
            )
            if answer.get("truncated"):
                raise Unreachable("the tree listing came back truncated")
            self._tree = {
                item["path"]: item["sha"]
                for item in answer["tree"]
                if item["type"] == "blob"
            }
        return self._tree

    def blob_of(self, path):
        return self.tree().get(path)

    def under(self, prefix):
        return sorted(p for p in self.tree() if p.startswith(prefix + "/"))

    def read(self, blob, path=None):
        answer = json.loads(self._gh(f"repos/{self.repository}/git/blobs/{blob}"))
        return base64.b64decode(answer["content"])

    def read_local(self, blob):
        """Nothing is local here: the comparison that needs it stays cautious."""


class DirectorySource:
    """Plugin directories or a checkout on disk. No network.

    A checkout is a directory with `plugins/` in it and maps one to one. A
    plugin directory is recognized by its manifest and stands for
    `plugins/<name>/`, whatever the directory itself is called: an installed
    copy sits under a commit id.
    """

    def __init__(self, directories, fallback):
        self.roots = []
        for directory in directories:
            root = Path(directory)
            manifest = root / ".claude-plugin" / "plugin.json"
            if (root / "plugins").is_dir():
                self.roots.append(("", root))
            elif manifest.is_file():
                name = json.loads(manifest.read_text(encoding="utf-8"))["name"]
                self.roots.append((f"plugins/{name}/", root))
            else:
                raise Problem(f"neither a checkout nor a plugin directory: {root}")
        self.name = ", ".join(str(root) for _, root in self.roots)
        self.fallback = fallback

    def _file(self, path):
        for prefix, root in self.roots:
            if path.startswith(prefix):
                candidate = root / path[len(prefix) :]
                if candidate.is_file():
                    return candidate
        return None

    def _load(self, path):
        """The template as git stores it, or None.

        A checkout with autocrlf holds text with CRLF that the repository has
        with LF, and the blob id is the repository's. So text is read back to
        LF, on the assumption every template here meets: none is stored with
        CRLF on purpose.
        """
        found = self._file(path)
        if found is None:
            return None
        data = found.read_bytes()
        return data if b"\0" in data else data.replace(b"\r\n", b"\n")

    def blob_of(self, path):
        data = self._load(path)
        return None if data is None else blob_id(data)

    def under(self, prefix):
        for root_prefix, root in self.roots:
            if prefix.startswith(root_prefix):
                directory = root / prefix[len(root_prefix) :]
                if directory.is_dir():
                    return sorted(
                        f"{prefix}/{f.relative_to(directory).as_posix()}"
                        for f in directory.rglob("*")
                        if f.is_file()
                    )
        return []

    def read(self, blob, path=None):
        data = self._load(path) if path else None
        if data is not None and blob_id(data) == blob:
            return data
        # The version a copy started from is no longer on disk. A checkout
        # still has it in its object store; an installed plugin does not.
        local = self.read_local(blob)
        return self.fallback.read(blob) if local is None else local

    def read_local(self, blob):
        """A blob from a checkout's object store, or None. Never the network."""
        for _, root in self.roots:
            try:
                done = git("-C", str(root), "cat-file", "blob", blob)
            except FileNotFoundError:
                break
            if done.returncode == 0:
                return done.stdout
        return None


class Lock:
    def __init__(self, repo):
        self.repo = Path(repo)
        self.path = self.repo / LOCK
        self.exists = self.path.is_file()
        data = {}
        if self.exists:
            try:
                data = json.loads(self.path.read_text(encoding="utf-8"))
            except ValueError as error:
                raise Problem(f"{LOCK} is not valid JSON: {error}") from None
        # A lock somebody edited by hand can hold any JSON at all. Each level is
        # checked for its shape first, so the answer is a sentence and exit 2
        # rather than a traceback.
        if not isinstance(data, dict):
            raise Problem(f"{LOCK} is not a JSON object")
        self.repository = data.get("repository", DEFAULT_REPOSITORY)
        self.ref = data.get("ref", DEFAULT_REF)
        self.files = data.get("files", {})
        self.directories = data.get("directories", {})
        self.skipped = data.get("skipped", {})

        def objects(*values):
            return all(isinstance(value, dict) for value in values)

        entries = self.files.values() if objects(self.files) else [None]
        refusals = [e["declined"] for e in entries if objects(e) and "declined" in e]
        names = [self.directories, self.skipped]
        names = [v for table in names if objects(table) for v in table.values()]
        if not (
            objects(self.files, self.directories, self.skipped, *entries, *refusals)
            and all(isinstance(name, str) for name in names)
        ):
            raise Problem(f"{LOCK} does not have the shape this script writes")
        if not REPOSITORY_RE.match(str(self.repository)):
            raise Problem(f"{LOCK}: not an owner/name repository: {self.repository}")
        if not REF_RE.match(str(self.ref)):
            raise Problem(f"{LOCK}: not a usable ref: {self.ref}")
        for copy, entry in self.files.items():
            relative(copy, f"{LOCK}: a copy")
            if not isinstance(entry.get("template"), str):
                raise Problem(f"{LOCK}: {copy} names no template")
            relative(entry["template"], f"{LOCK}: the template of {copy}")
            blobs = [entry.get("blob", "")]
            if "declined" in entry:
                blobs.append(entry["declined"].get("blob", ""))
            if not all(BLOB_RE.match(str(blob)) for blob in blobs):
                raise Problem(f"{LOCK}: {copy} carries something that is no blob id")
        for copy, template in self.directories.items():
            relative(copy, f"{LOCK}: a directory")
            relative(template, f"{LOCK}: the template of {copy}")
        for template in self.skipped:
            relative(template, f"{LOCK}: a skipped template")

    def write(self):
        data = {"repository": self.repository, "ref": self.ref, "files": self.files}
        for name in ("directories", "skipped"):
            if getattr(self, name):
                data[name] = getattr(self, name)
        # Written beside the lock and moved into place: an interrupted write
        # would otherwise leave half a file, and every later --check exits 2.
        scratch = self.path.with_name(LOCK + ".new")
        scratch.write_text(
            json.dumps(data, indent=2, sort_keys=True) + "\n", encoding="utf-8"
        )
        os.replace(scratch, self.path)

    def entry(self, copy):
        if copy not in self.files:
            raise Problem(f"{copy} is not in {LOCK}")
        return self.files[copy]

    def within(self, copy):
        """The recorded copies `copy` names: itself, or all in that directory."""
        if copy in self.directories:
            return sorted(c for c in self.files if c.startswith(copy + "/"))
        self.entry(copy)
        return [copy]


def beneath(copy, template, path):
    """Where a file of a template directory lands in the copied directory."""
    return f"{copy}/{path[len(template) + 1 :]}"


def arrivals(lock, source, only=None):
    """Files a copied directory's template gained since: (directory, copy, template)."""
    known = {entry["template"] for entry in lock.files.values()} | set(lock.skipped)
    return [
        (copy, beneath(copy, template, path), path)
        for copy, template in sorted(lock.directories.items())
        if only in (None, copy)
        for path in source.under(template)
        if path not in known
    ]


# What --update does to a copy whose template moved, and how --check words it.
# One table, so the report cannot promise something the update does not do.
UPDATES = {
    "replace": "the copy is unchanged here, so the update replaces it",
    "record": "the copy already matches, so the update only records it",
    "follows": "the copy already carries the change, so the update only records it",
    "merge": "the copy was adapted here, so the update is a merge",
}
# The two kinds that leave the copy alone: only the lock is behind.
RECORDABLE = ("record", "follows")


def pending(data, blob, current, source, template):
    if same(data, blob):
        return "replace"
    if same(data, current):
        return "record"
    if follows(data, blob, current, source, template):
        return "follows"
    return "merge"


# A pin's moving part: a commit digest, or a dotted version with its suffix.
PIN_RE = re.compile(r"\b[0-9a-f]{40}\b|\bv?\d+(?:\.\d+)+(?:[-+][0-9A-Za-z.+-]*)?")


def skeleton(line):
    """A line with its pins blanked, so two lines of one setting compare equal."""
    return PIN_RE.sub("<pin>", line)


def raised_pins_only(data, old, new):
    """Whether the template did nothing but raise pins the copy has or never had.

    The three-way merge calls a conflict what is none: a copy adapted on the
    line beside a pin, or without the section the pin sits in, has nothing to
    take, yet the two edits meet. Here every changed line must be the same line
    with other pins. The copy then follows when it holds the raised line, or
    holds no line of that setting and none of the pins that were replaced. A
    setting is the words a line says before its first pin; a copy line with
    all of them is the copy's own, however it is spaced, started or commented,
    and stays a merge for a person.
    """
    before, after = (
        text.decode("utf-8", "replace").splitlines() for text in (old, new)
    )
    have = data.decode("utf-8", "replace").splitlines()
    written = [words(line) for line in have]
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(
        None, before, after, autojunk=False
    ).get_opcodes():
        if tag == "equal":
            continue
        if tag != "replace" or i2 - i1 != j2 - j1:
            return False
        for was, now in zip(before[i1:i2], after[j1:j2]):
            if skeleton(was) != skeleton(now):
                return False
            if now in have:
                continue
            text = now.lstrip()
            first = PIN_RE.search(text)
            if first is None:
                return False
            setting = words(text[: first.start()])
            if not setting or any(setting <= line for line in written):
                return False
            for pin, raised in zip(PIN_RE.findall(was), PIN_RE.findall(now)):
                if pin != raised and any(holds(line, pin) for line in have):
                    return False
    return True


def words(text):
    """The words of a line, without the punctuation or spacing between them."""
    return set(re.findall(r"\w+(?:[./-]\w+)*", text))


def holds(line, pin):
    """Whether `line` names `pin` as a whole token, not inside a longer version."""
    return re.search(rf"(?<![\w.]){re.escape(pin)}(?!\w)", line) is not None


def follows(data, blob, current, source, template):
    """Whether merging the template's change into the copy would change nothing.

    The old version comes from `read_local`, so a --source directory needs no
    network for it and a plugin directory, which has no history, gets the
    cautious answer.
    """
    old = source.read_local(blob)
    if old is None:
        return False
    new = source.read(current, template)
    if raised_pins_only(data, old, new):
        return True
    with tempfile.TemporaryDirectory() as scratch:
        probe = Path(scratch) / "copy"
        probe.write_bytes(data)
        return not merge(probe, old, new) and probe.read_bytes() == data


def findings(lock, source):
    """Every way the lock and the templates disagree: (copy, template, text, kind).

    `kind` is the UPDATES key for a template that changed, and None otherwise.
    """
    found = []
    for copy, entry in sorted(lock.files.items()):
        template, blob = entry["template"], entry["blob"]
        target = lock.repo / copy
        if not target.is_file():
            text = f"the copy is gone; drop it from {LOCK}"
            found.append((copy, template, text, None))
            continue
        current = source.blob_of(template)
        if current is None:
            found.append((copy, template, "the template was removed or moved", None))
            continue
        if current == blob or entry.get("declined", {}).get("blob") == current:
            continue
        kind = pending(target.read_bytes(), blob, current, source, template)
        found.append((copy, template, f"the template changed; {UPDATES[kind]}", kind))
    for directory, copy, template in arrivals(lock, source):
        text = f"new in the template; --update or --decline {directory}"
        if (lock.repo / copy).exists():
            text = "new in the template, and this repository has its own file there"
        found.append((copy, template, text, None))
    return found


def check(lock, source):
    found = findings(lock, source)
    moved_on = [f for f in found if f[3] not in RECORDABLE]
    behind = [f for f in found if f[3] in RECORDABLE]
    if behind:
        print(
            f"Copies that already follow their template from {source.name}; "
            f"only {LOCK} is behind:\n"
        )
        for copy, template, text, _ in behind:
            print(f"  {copy}\n    from {template}\n    {text}")
        print("\nRecord them with: python3 scripts/repo_setup_templates.py --record")
    if not moved_on:
        return 0
    if behind:
        print()
    print(
        f"Templates from {source.name} that moved since this repository copied them:\n"
    )
    for copy, template, text, _ in moved_on:
        print(f"  {copy}\n    from {template}\n    {text}")
    print(
        "\nNothing was changed. Tell the person, and offer per file:\n"
        "  python3 scripts/repo_setup_templates.py --diff COPY      what changed in the template\n"
        "  python3 scripts/repo_setup_templates.py --update COPY    take it, on a branch of its own\n"
        '  python3 scripts/repo_setup_templates.py --decline COPY --reason "…"   keep the copy as it is'
    )
    return 1


def record(lock, source, copy=None):
    """Bring the lock up to every copy that already follows its template.

    With `copy`, that one copy whatever it holds: the person says the merge
    is resolved, which the script cannot tell when the resolution kept the
    repository's own side. The marked merge beside it is removed.
    """
    count = 0
    if copy:
        entry = lock.entry(copy)
        current = source.blob_of(entry["template"])
        if current is None:
            raise Problem(f"{source.name} has no template at {entry['template']}")
        lock.files[copy] = {"template": entry["template"], "blob": current}
        conflict = lock.repo / (copy + ".conflict")
        if conflict.is_file():
            conflict.unlink()
        print(f"{copy}: recorded")
        count = 1
    else:
        for found, template, _, kind in findings(lock, source):
            if kind in RECORDABLE:
                blob = source.blob_of(template)
                lock.files[found] = {"template": template, "blob": blob}
                print(f"{found}: recorded")
                count += 1
    if count:
        lock.write()
    return 0


def add(lock, source, copy, template, blob):
    listed = source.under(template)
    if listed:
        if blob:
            raise Problem("--blob names one file's origin; a directory has many")
        lock.directories[copy] = template
        pairs = [(beneath(copy, template, path), path) for path in listed]
    else:
        pairs = [(copy, template)]
    for target, path in pairs:
        if not (lock.repo / target).is_file():
            raise Problem(f"there is no file at {target} to record")
        origin = blob or source.blob_of(path)
        if origin is None:
            raise Problem(f"{source.name} has no template at {path}")
        lock.files[target] = {"template": path, "blob": origin}
    lock.write()
    print(f"recorded {len(pairs)} file(s) in {LOCK}")
    return 0


def moved(lock, source, copy):
    """What `copy` names, sorted: the entries whose template moved, and the stuck.

    A template that is gone and a copy that is gone are named and left alone,
    so one such file does not keep the rest of a directory from moving.
    """
    changed, stuck = [], 0
    for target in lock.within(copy):
        entry = lock.files[target]
        current = source.blob_of(entry["template"])
        if current is None:
            print(f"{target}: left alone, its template was removed or moved")
            stuck += 1
        elif not (lock.repo / target).is_file():
            print(f"{target}: left alone, the copy is gone; drop it from {LOCK}")
            stuck += 1
        elif current != entry["blob"]:
            changed.append((target, entry, current))
    return changed, stuck


def diff(lock, source, copy):
    for _, entry, current in moved(lock, source, copy)[0]:
        old = source.read(entry["blob"])
        new = source.read(current, entry["template"])
        if b"\0" in old or b"\0" in new:
            print(f"{entry['template']}: a binary file, and it changed")
            continue
        sys.stdout.writelines(
            difflib.unified_diff(
                old.decode("utf-8", "replace").splitlines(keepends=True),
                new.decode("utf-8", "replace").splitlines(keepends=True),
                f"{entry['template']} when copied",
                f"{entry['template']} now",
            )
        )
    return 0


def merge(target, old, new):
    """Three-way merge `new` into the file at `target`. Returns the conflicts."""
    with tempfile.TemporaryDirectory() as scratch:
        base, other = Path(scratch) / "base", Path(scratch) / "other"
        base.write_bytes(old)
        other.write_bytes(new)
        done = git(
            "merge-file",
            *("-L", "this repository", "-L", "template when copied"),
            *("-L", "template now", str(target), str(base), str(other)),
        )
    if done.returncode > 127:
        reason = done.stderr.decode("utf-8", "replace").strip()
        raise Problem(f"git merge-file could not merge {target}: {reason}")
    return done.returncode


def update(lock, source, copy):
    """Take what moved. 1 when anything is left for a person, 0 otherwise."""
    changed, open_ends = moved(lock, source, copy)
    for _, arrival, path in arrivals(lock, source, copy):
        current = source.blob_of(path)
        target = lock.repo / arrival
        if target.exists():
            # Not a copy of anything: a file this repository put there itself.
            if not (target.is_file() and same(target.read_bytes(), current)):
                print(
                    f"{arrival}: left alone, this repository has its own file "
                    "there; reconcile the two by hand, then --add it"
                )
                open_ends += 1
                continue
        else:
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(source.read(current, path))
        lock.files[arrival] = {"template": path, "blob": current}
        print(f"{arrival}: added")
    for target, entry, current in changed:
        file = lock.repo / target
        what = pending(
            file.read_bytes(), entry["blob"], current, source, entry["template"]
        )
        if what in RECORDABLE:
            print(f"{target}: {UPDATES[what]}")
        else:
            # Both versions are in hand before the copy is touched, so a source
            # that cannot be read leaves the file and the lock as they were.
            new = source.read(current, entry["template"])
            if what == "replace":
                file.write_bytes(new)
                print(f"{target}: replaced")
            else:
                # Merged beside the copy, never in it: a conflict marker in
                # mise.toml or a settings file breaks the tool that reads it,
                # and with it the chain a person would resolve the conflict
                # with. A clean merge replaces the copy; a conflicted one
                # lands next to it as <copy>.conflict, and the copy stays.
                # The lock entry stays where it was on a conflict, so --check
                # keeps reporting the merge until the copy carries the change;
                # then it is a copy that follows, and --record closes it.
                probe = file.with_name(file.name + ".conflict")
                probe.write_bytes(file.read_bytes())
                left = merge(probe, source.read(entry["blob"]), new)
                if left:
                    open_ends += left
                    print(
                        f"{target}: {left} conflict(s), marked in {probe.name} "
                        f"beside it; resolve them there, move it over the copy, "
                        f"then --record {target}"
                    )
                    continue
                # Into the file rather than over it: the copy keeps its mode,
                # the executable bit of a hook or a script included.
                file.write_bytes(probe.read_bytes())
                probe.unlink()
                print(f"{target}: merged")
        lock.files[target] = {"template": entry["template"], "blob": current}
        # After each file, so an error further on cannot leave a copy that
        # moved beside a lock that says it did not.
        lock.write()
    lock.write()
    return 1 if open_ends else 0


def decline(lock, source, copy, reason):
    if not reason or not reason.strip():
        raise Problem("--decline needs --reason: the next reader has to know why")
    reason = reason.strip()
    # A file the template gained has no copy to keep as it is. Declining the
    # directory records the file as one this repository does not take.
    for _, _, path in arrivals(lock, source, copy):
        lock.skipped[path] = reason
    for _, entry, current in moved(lock, source, copy)[0]:
        entry["declined"] = {"blob": current, "reason": reason}
    lock.write()
    return 0


def main():
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    action = parser.add_mutually_exclusive_group(required=True)
    action.add_argument("--check", action="store_true")
    action.add_argument("--record", nargs="?", const=True, metavar="COPY")
    action.add_argument("--add", nargs=2, metavar=("COPY", "TEMPLATE"))
    action.add_argument("--diff", metavar="COPY")
    action.add_argument("--update", metavar="COPY")
    action.add_argument("--decline", metavar="COPY")
    parser.add_argument("--reason", help="with --decline: why the copy stays as it is")
    parser.add_argument("--blob", help="with --add: the blob the copy started from")
    parser.add_argument("--repo", default=".", help="the repository holding the copies")
    parser.add_argument(
        "--source",
        action="append",
        default=[],
        metavar="DIR",
        help="a plugin directory or a checkout to read instead of GitHub; repeatable",
    )
    arguments = parser.parse_args()

    try:
        lock = Lock(arguments.repo)
        if (arguments.check or arguments.record) and not lock.exists:
            return 0
        source = GitHubSource(lock.repository, lock.ref)
        if arguments.source:
            source = DirectorySource(arguments.source, source)
        if arguments.check:
            return check(lock, source)
        if arguments.record:
            copy = (
                None if arguments.record is True else relative(arguments.record, "COPY")
            )
            return record(lock, source, copy)
        if arguments.add:
            copy = relative(arguments.add[0], "COPY")
            template = relative(arguments.add[1], "TEMPLATE")
            if arguments.blob and not BLOB_RE.match(arguments.blob):
                raise Problem(f"not a blob id: {arguments.blob}")
            return add(lock, source, copy, template, arguments.blob)
        if arguments.diff:
            return diff(lock, source, relative(arguments.diff, "COPY"))
        if arguments.update:
            return update(lock, source, relative(arguments.update, "COPY"))
        return decline(
            lock, source, relative(arguments.decline, "COPY"), arguments.reason
        )
    except Problem as error:
        print(f"repo_setup_templates.py: {error}", file=sys.stderr)
        return 2
    except Unreachable as error:
        hint = (
            "The version a copy started from is in none of the --source "
            "directories, so it has to come from gh or a checkout with history."
            if arguments.source
            else "Pass --source DIR to read a plugin directory or a checkout."
        )
        print(
            f"repo_setup_templates.py: cannot read the templates ({error}). Nothing was "
            f"compared or changed. {hint}",
            file=sys.stderr,
        )
        return 3


if __name__ == "__main__":
    sys.exit(main())
