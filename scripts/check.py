#!/usr/bin/env python3
"""Run every check this repository can run on one machine, in order, each with a time limit.

    python scripts/check.py             every step: guards, format, build, the Linux test suite
    python scripts/check.py --quick     the guards and the format check only, and it says so
    python scripts/check.py --list      print the steps and run nothing
    python scripts/check.py --self-test the machinery, and that no CI guard is missing here

Any other argument stops the gate with exit code 2. Each step's seconds are printed after it ends,
with its share of its limit when that is more than 80 %, and such a step is named again after the
last step. A step past its limit is stopped with everything it started, the test container included.

WHY THIS EXISTS. CI splits this repository's checks across jobs and workflows, and nothing ran
all of them locally with one command. The guards here are the ones CI runs; the self-test (run in
CI) fails when a workflow runs a script this gate neither runs nor names, with a reason, in
NOT_LOCAL - so the two lists cannot drift apart unnoticed.

Passing here is not passing in CI. CI builds on four operating systems, and two of its checks
read output only a CI run produces (coverage, the packed .nupkg). This gate says what it ran.

THE TESTS RUN IN THE LINUX CONTAINER (Dockerfile.linux-test), which needs Docker and nothing
else. That is deliberate: it is CI's own "linux container build & test" image, and on a machine
where application control blocks freshly built assemblies it is the only way the suite runs.

IT IS PYTHON, NOT A SHELL SCRIPT, ON PURPOSE. On Windows the word `bash` starts a different shell
depending on where it is typed, and the shell's `timeout` there is another program entirely.
`subprocess` gives one behaviour everywhere, and a time limit that is the same everywhere.
"""

import contextlib
import io
import os
import re
import signal
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path

# Every argument the gate takes (D52). Anything else stops it with exit code 2: a mistyped
# '--quik' used to run the whole gate without a word.
KNOWN_ARGS = ("--self-test", "--quick", "--list")

ROOT = Path(__file__).resolve().parents[1]
WORKFLOWS = ROOT / ".github" / "workflows"

# Set in the environment of every step, so a step that started the gate again is refused.
RUNNING = "DOCTOOLKIT_GATE_RUNNING"

PY = sys.executable          # the interpreter running the gate, not whichever is first on PATH

TEST_CONTAINER = "doctoolkit-linux-test-run"

# A step that took more than this percent of its time limit is near its limit, and says so (D53).
# A whole number, so a step at exactly 80 % is compared without a rounding error.
NEAR_LIMIT = 80


class Step:
    """One check: a name a person recognises, a command (a list, never a shell string), a time
    limit in seconds, and whether --quick runs it."""

    def __init__(self, name, command, timeout, quick=True, cleanup=None):
        self.name, self.command, self.timeout, self.quick = name, command, timeout, quick
        # A command run before the step starts and again when it times out (D52), for what the
        # step starts outside its own process tree: the test container.
        self.cleanup = cleanup


def _guard(script, *args, timeout=180):
    return Step(" ".join([script, *args]), [PY, f"scripts/{script}", *args], timeout)


STEPS = [
    # The gate's own self-test first. It once passed here and failed in CI: it had last run
    # before ci.yml began to run it, so it never saw itself in the workflows.
    _guard("check.py", "--self-test"),
    # Then the guards' self-tests: a guard whose own test fails says nothing about the tree.
    _guard("backup-working-half.py", "--self-test"),
    _guard("check-action-pins.py", "--self-test"),
    _guard("check-art.py", "--self-test"),
    _guard("check-changelog-curated.py", "--self-test"),
    _guard("check-doc-blocks.py", "--self-test"),
    _guard("check-docs-layout.py", "--self-test"),
    _guard("check-landing-calls.py", "--self-test"),
    _guard("check-mutation-scope.py", "--self-test"),
    _guard("check-no-private-references.py", "--self-test"),
    _guard("check-package-contents.py", "--self-test"),
    _guard("check-packed-install.py", "--self-test"),
    _guard("check-readme-conversions.py", "--self-test"),
    _guard("check-readme-shape.py", "--self-test"),
    _guard("check-render-policy.py", "--self-test"),
    _guard("filter-codeql-sarif.py", "--self-test"),
    _guard("gen-type-index.py", "--self-test"),
    _guard("set-floors.py", "--self-test"),
    # The guards, on this tree.
    _guard("check-action-pins.py"),
    _guard("check-art.py"),
    _guard("check-configureawait.py"),
    _guard("check-core-sharing.py"),
    _guard("check-dependabot-scoping.py"),
    _guard("check-doc-blocks.py"),
    _guard("check-doc-snippets.py"),
    _guard("check-docs-layout.py"),
    _guard("check-landing-calls.py"),
    _guard("check-mutation-scope.py"),
    _guard("check-no-private-references.py"),
    _guard("check-package-description.py"),
    _guard("check-readme-conversions.py"),
    _guard("check-readme-coverage.py"),
    _guard("check-readme-shape.py"),
    _guard("check-render-policy.py"),
    _guard("check-workflow-tools.py"),
    _guard("gen-capability-matrix.py", "--check"),
    _guard("gen-guard-inventory.py", "--check"),
    _guard("gen-readme-snippets.py", "--check"),
    _guard("gen-repository-layout.py", "--check"),
    _guard("gen-third-party-notices.py", "--check"),
    _guard("gen-type-index.py", "--check"),
    _guard("repair-lockfiles.py", "--check"),
    Step("dotnet format", ["dotnet", "format", "DocToolkit.sln", "--verify-no-changes"], 900),
    # --no-incremental: an unchanged project re-emits no warnings, so -warnaserror alone can
    # pass on a tree that has them.
    Step("build (Release, warnings are errors)",
         ["dotnet", "build", "DocToolkit.sln", "-c", "Release", "-warnaserror", "--no-incremental"],
         1200, quick=False),
    Step("tests: build the Linux image",
         ["docker", "build", "-f", "Dockerfile.linux-test", "-t", "doctoolkit-linux-test", "."],
         1800, quick=False),
    # The container has a name of its own (D52): `docker run` asks the Docker service to start
    # it, so it is no child of this gate, and stopping the step's process tree cannot reach it.
    # Removed by that name before the step (a container left by an earlier run would fail this
    # one) and when it times out. ITS LIMIT: one name, so two gates running the whole suite at
    # once on one machine would collide; the second removes the first one's container.
    Step("tests: run the suite in it",
         ["docker", "run", "--rm", "--name", TEST_CONTAINER, "doctoolkit-linux-test"],
         1800, quick=False, cleanup=["docker", "rm", "-f", TEST_CONTAINER]),
]

# Scripts a workflow runs that this gate does not, each with the reason. An entry is a hole in
# the gate, so it needs one; the self-test fails on a workflow script that is in neither list.
NOT_LOCAL = {
    "automerge-eligible.py": "decides on a Dependabot PR's own metadata, given by the workflow",
    "check-changelog-curated.py": "its real run reads a release's version; the self-test runs here",
    "check-coverage.py": "reads the cobertura reports of CI's test matrix; the container run makes none",
    "check-guide-output.py": "its byte counts are anchored to the Linux runner's fonts",
    "check-package-contents.py": "reads the packed .nupkg, which only release and CI build",
    "check-packed-install.py": "installs the packed .nupkg, which only release and CI build",
    "extract-changelog-section.py": "a release step: it prints one version's notes",
    "filter-codeql-sarif.py": "its real run reads CodeQL's SARIF; the self-test runs here",
}


def workflow_scripts(text):
    """Every scripts/<name>.py a workflow file runs, by file name."""
    return set(re.findall(r"python3?\s+scripts/([A-Za-z0-9_.-]+\.py)", text))


def missing_from_gate(scripts, steps, not_local):
    """Scripts that no step runs and NOT_LOCAL does not name."""
    run = {Path(s.command[1]).name for s in steps if len(s.command) > 1 and s.command[1].startswith("scripts/")}
    return sorted(name for name in scripts if name not in run and name not in not_local)


def _show(line):
    """Write one line, whatever the console can display: a character it cannot encode costs one
    '?' on screen, never the reader thread (which would block the step on a full pipe)."""
    try:
        sys.stdout.write(line)
    except UnicodeEncodeError:
        encoding = getattr(sys.stdout, "encoding", None) or "ascii"
        sys.stdout.write(line.encode(encoding, errors="replace").decode(encoding))
    sys.stdout.flush()


def _cleanup(step, cwd):
    """Run the step's cleanup, if it has one. It never raises, and has a limit of its own."""
    if not step.cleanup:
        return
    try:
        subprocess.run(step.cleanup, cwd=cwd, capture_output=True, timeout=60)
    except (OSError, subprocess.SubprocessError):
        pass  # best effort: a failed cleanup must never fail the gate


def _stop_tree(proc):
    """Stop a step and every process it started (D52).

    The step's own process is not enough: `dotnet build` starts build servers, and a test that
    hangs keeps its children. On Windows `taskkill /T` follows the links from parent to child;
    elsewhere the step runs in a session of its own (see run_step), and the whole group is
    stopped. ITS LIMIT: on Windows a process whose parent has already gone is outside the tree.
    It never raises: the step's own process is stopped whatever else failed."""
    if sys.platform == "win32":
        try:
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                           capture_output=True, timeout=30)
        except (OSError, subprocess.SubprocessError):
            pass  # the process tree may already be gone
    else:
        try:
            os.killpg(proc.pid, signal.SIGKILL)
        except OSError:
            pass  # the process group may already be gone
    try:
        proc.kill()
    except OSError:
        pass  # the process may already be gone


def run_step(step, cwd=ROOT, show=True):
    """Run one step; show its whole output as it arrives. Returns (ok, reason, output).

    Never the last lines only: the line that explains a failure is often printed first."""
    cwd = Path(cwd)
    env = {**os.environ, "PYTHONIOENCODING": "utf-8", "PYTHONDONTWRITEBYTECODE": "1", RUNNING: "1"}
    _cleanup(step, cwd)
    # Off Windows, a session of its own, so _stop_tree can stop the whole group.
    session = {"start_new_session": True} if sys.platform != "win32" else {}
    try:
        proc = subprocess.Popen(step.command, cwd=cwd, env=env, stdout=subprocess.PIPE,
                                stderr=subprocess.STDOUT, text=True, encoding="utf-8",
                                errors="replace", bufsize=1, **session)
    except OSError as exc:
        return False, f"could not start: {exc}", ""

    lines = []

    def read():
        assert proc.stdout is not None
        with proc.stdout:
            for line in proc.stdout:
                lines.append(line)
                if show:
                    _show(line)

    reader = threading.Thread(target=read, daemon=True)
    reader.start()
    timed_out = False
    try:
        proc.wait(timeout=step.timeout)
    except subprocess.TimeoutExpired:
        timed_out = True
        _stop_tree(proc)        # everything the step started, not its own process alone
        proc.wait()
        _cleanup(step, cwd)     # and what it started outside its tree, by name
    reader.join(timeout=5.0)
    output = "".join(lines)
    if timed_out:
        return False, f"timed out after {step.timeout} s", output
    if proc.returncode != 0:
        return False, f"exit code {proc.returncode}", output
    return True, "", output


def run(steps, show=True, cwd=ROOT, clock=time.monotonic):
    """Run the steps in order, stop at the first failure. 0 only when every step passed; a gate
    with no steps returns 1, because it checked nothing.

    A step that used more than NEAR_LIMIT percent of its time limit says so on its line of seconds, and
    a run that passed names it again after the last step (D53): the two container steps have
    1800 s each, and a step at 1700 s passed without a word until a busy day stopped it."""
    if not steps:
        print("check: no steps to run, so nothing was checked.", flush=True)
        return 1
    near_limit = []
    for position, step in enumerate(steps, start=1):
        print(f"\n== {position}/{len(steps)}  {step.name}", flush=True)
        started = clock()
        ok, reason, _ = run_step(step, cwd=cwd, show=show)
        seconds = clock() - started
        if seconds * 100 > NEAR_LIMIT * step.timeout:
            percent = int(seconds * 100 / step.timeout)      # the whole percent, rounded down
            print(f"-- {step.name}: {seconds:.1f} s, {percent} % of its limit of {step.timeout} s", flush=True)
            near_limit.append(f"{step.name} ({percent} % of {step.timeout} s)")
        else:
            print(f"-- {step.name}: {seconds:.1f} s", flush=True)
        if not ok:
            print(f"\nFAILED at step {position}, {step.name}: {reason}", flush=True)
            return 1
    print(f"\nAll {len(steps)} local checks passed.", flush=True)
    if near_limit:
        print(f"Near its limit: {', '.join(near_limit)}.", flush=True)
    return 0


# ---------------------------------------------------------------------------
# Self-test: the machinery with tiny commands, then the drift check against the workflows.

# The hung step (D52): it starts a child, then hangs. Both end by themselves within 40 s, so a
# failing case cannot leave them on the machine for long.
_CHILD = """
import os, sys, time
beat = sys.argv[1]
with open(beat + '.pid', 'w') as out:
    out.write(str(os.getpid()))
end = time.monotonic() + 40
while time.monotonic() < end:
    with open(beat, 'a') as out:
        out.write('.')
    time.sleep(0.1)
"""

_PARENT = """
import os, subprocess, sys, time
with open(sys.argv[2] + '.parent', 'w') as out:
    out.write(str(os.getpid()))
subprocess.Popen([sys.executable, '-c', sys.argv[1], sys.argv[2]])
print('started a child', flush=True)
time.sleep(40)
"""


def _wait_for(path, seconds=20.0):
    end = time.monotonic() + seconds
    while time.monotonic() < end:
        if path.exists() and path.read_text():
            return True
        time.sleep(0.05)
    return False


def _still_beating(beat):
    time.sleep(0.5)
    before = beat.stat().st_size
    time.sleep(1.0)
    return beat.stat().st_size != before


def _stop_leftovers(beat):
    """Whatever a failing case left running is stopped here, by its own process ID and no other."""
    for suffix in (".pid", ".parent"):
        try:
            os.kill(int(Path(str(beat) + suffix).read_text()), signal.SIGTERM)
        except (OSError, ValueError):
            pass  # the pid file may be stale, empty or gone

def _named(name, limit):
    return Step(name, [PY, "-c", "pass"], limit)


def _run_lines(steps, times, cwd):
    """The lines run() printed, with a clock that returns the given times in turn. An error is
    returned as its own line, so a case on code without the clock fails instead of crashing."""
    printed = io.StringIO()
    ticks = iter(times)
    try:
        with contextlib.redirect_stdout(printed):
            run(steps, show=False, cwd=cwd, clock=lambda: next(ticks))
    except Exception as error:      # noqa: BLE001 - reported as a failed case, not raised
        return [f"error: {error!r}"]
    return [line for line in printed.getvalue().splitlines() if line.strip()]


def self_test():
    bad = []

    def expect(name, ok):
        if not ok:
            bad.append(name)

    def tiny(code, timeout=30):
        return Step("tiny", [PY, "-c", code], timeout)

    with tempfile.TemporaryDirectory() as tmp:
        ok, _, out = run_step(tiny("print('one'); print('two')"), cwd=tmp, show=False)
        expect("a passing step passes and keeps all its output", ok and out.splitlines() == ["one", "two"])

        ok, reason, out = run_step(tiny("print('why it failed'); import sys; sys.exit(3)"), cwd=tmp, show=False)
        expect("a failing step fails, says its exit code, and keeps the first line",
               not ok and "exit code 3" in reason and "why it failed" in out)

        ok, reason, _ = run_step(tiny("import time; time.sleep(30)", timeout=1), cwd=tmp, show=False)
        expect("a step past its time limit fails and says so", not ok and "timed out" in reason)

        ok, reason, _ = run_step(Step("missing", ["no-such-program-d48"], 10), cwd=tmp, show=False)
        expect("a command that cannot start fails", not ok and "could not start" in reason)

        ok, _, out = run_step(tiny(f"import os; print(os.environ.get('{RUNNING}'))"), cwd=tmp, show=False)
        expect("every step sees the marker that stops a nested gate", out.strip() == "1")

        # D52: a step past its limit is stopped with everything it started. The step starts a
        # child and hangs; the child writes a beat ten times a second, so the case can see
        # whether it still runs without asking the system about a process ID.
        beat = Path(tmp) / "beat.txt"
        hung = Step("hangs with a child", [PY, "-c", _PARENT, _CHILD, str(beat)], 4)
        try:
            ok, reason, out = run_step(hung, cwd=tmp, show=False)
            started = _wait_for(Path(str(beat) + ".pid"), seconds=1)
            expect("the hung step's child started, so the case below proves something",
                   started and "started a child" in out)
            expect("a step past its time limit is stopped with the child it started",
                   not ok and "timed out" in reason and started and not _still_beating(beat))
        finally:
            _stop_leftovers(beat)

        # D52: a step's cleanup runs before it starts and again when it times out. The test
        # container is not a child of the gate, so only a cleanup by its name reaches it.
        cleaned = Path(tmp) / "cleaned.txt"
        mark = [PY, "-c", f"open({str(cleaned)!r}, 'a').write('x')"]
        passing = tiny("pass")
        passing.cleanup = mark
        run_step(passing, cwd=tmp, show=False)
        expect("a step's cleanup runs before the step starts",
               cleaned.exists() and cleaned.read_text() == "x")
        cleaned.unlink(missing_ok=True)
        slow = tiny("import time; time.sleep(30)", timeout=1)
        slow.cleanup = mark
        run_step(slow, cwd=tmp, show=False)
        expect("a step's cleanup runs again when the step times out",
               cleaned.exists() and cleaned.read_text() == "xx")

        # D52: each step's seconds are printed after it ends.
        printed = io.StringIO()
        with contextlib.redirect_stdout(printed):
            run([tiny("pass")], show=False, cwd=tmp)
        expect("each step's seconds are printed after it ends",
               re.search(r"^-- tiny: \d+\.\d s$", printed.getvalue(), re.M) is not None)

        # D53: a step that used more than 80 % of its limit says so, on its own line and after
        # the last step. The clock is given, so the seconds are exact and the case is not timed.
        lines = _run_lines([_named("the suite", 1800), _named("the guards", 100)],
                           [0.0, 1505.0, 2000.0, 2012.3], cwd=tmp)
        expect("a step at more than 80 % of its limit says so, on its line and after the last step",
               "-- the suite: 1505.0 s, 83 % of its limit of 1800 s" in lines
               and "-- the guards: 12.3 s" in lines
               and lines[-2:] == ["All 2 local checks passed.", "Near its limit: the suite (83 % of 1800 s)."])
        lines = _run_lines([_named("at the line", 100)], [0.0, 80.0], cwd=tmp)
        expect("a step at exactly 80 % of its limit says nothing about it",
               "-- at the line: 80.0 s" in lines and lines[-1] == "All 1 local checks passed."
               and not any("limit" in line for line in lines))

        # D52: an unknown argument is refused. Run as a nested gate, so the old code (which ran
        # every step for '--quik') is refused by the marker instead, and this case still fails.
        mistyped = subprocess.run([PY, str(Path(__file__).resolve()), "--quik"], cwd=tmp,
                                  env={**os.environ, RUNNING: "1"}, capture_output=True, text=True)
        expect("an unknown argument stops the gate with exit code 2 and names the three it takes",
               mistyped.returncode == 2 and all(a in mistyped.stdout for a in KNOWN_ARGS))

        expect("an empty gate fails, because it checked nothing", run([], show=False, cwd=tmp) == 1)
        expect("the gate stops at the first failure",
               run([tiny("import sys; sys.exit(1)"), tiny("open('ran', 'w')")], show=False, cwd=tmp) == 1
               and not (Path(tmp) / "ran").exists())

    # The drift check, first on a sample, then on this repository's workflows.
    sample = "run: |\n  python3 scripts/a.py --check\n  python scripts/b.py\n  python3 scripts/c.py x\n"
    expect("workflow scripts are read by name", workflow_scripts(sample) == {"a.py", "b.py", "c.py"})
    expect("a script in neither list is reported",
           missing_from_gate({"a.py", "b.py", "c.py"}, [_guard("a.py")], {"b.py": "why"}) == ["c.py"])

    found = set()
    for workflow in sorted(WORKFLOWS.glob("*.yml")):
        found |= workflow_scripts(workflow.read_text(encoding="utf-8"))
    expect(f"the workflows were read ({len(found)} scripts found)", len(found) >= 20)
    missing = missing_from_gate(found, STEPS, NOT_LOCAL)
    expect(f"every script CI runs is a step here or named in NOT_LOCAL (missing: {missing})", not missing)
    stale = sorted(name for name in NOT_LOCAL if name not in found)
    expect(f"NOT_LOCAL names only scripts a workflow runs (stale: {stale})", not stale)
    absent = sorted({Path(s.command[1]).name for s in STEPS if len(s.command) > 1
                     and s.command[1].startswith("scripts/") and not (ROOT / s.command[1]).exists()})
    expect(f"every step's script exists (absent: {absent})", not absent)

    for name in bad:
        print(f"::error::self-test case '{name}' failed")
    if bad:
        print(f"::error::self-test failed {len(bad)} case(s)")
        return 1
    print("self-test passed")
    return 0


def main(argv):
    unknown = [a for a in argv if a not in KNOWN_ARGS]
    if unknown:
        print(f"check: unknown argument {unknown[0]}. It takes {', '.join(KNOWN_ARGS)}.", flush=True)
        return 2
    if "--self-test" in argv:
        return self_test()
    steps = [s for s in STEPS if s.quick] if "--quick" in argv else STEPS
    if "--list" in argv:
        for position, step in enumerate(steps, start=1):
            print(f"{position}. {step.name}  ({step.timeout} s)")
        return 0
    if os.environ.get(RUNNING):
        print("check: the gate is already running in a parent process and will not start inside "
              "itself. A step must never run scripts/check.py.", flush=True)
        return 1
    code = run(steps)
    if "--quick" in argv:
        print("--quick: the build and the test suite did NOT run.", flush=True)
    return code


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
