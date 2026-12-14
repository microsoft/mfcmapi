# Fuzzing MFCMAPI

MFCMAPI supports fuzzing with [libFuzzer](https://llvm.org/docs/LibFuzzer.html) and the [fsanitize](https://learn.microsoft.com/en-us/cpp/build/reference/fsanitize?view=msvc-170) switch in Visual Studio. See [fuzz.cpp](../fuzz/fuzz.cpp) for implementation details.

## Prerequisites

- Visual Studio 2026 with Spectre-mitigated MFC libraries and the C++ AddressSanitizer component
- PowerShell 7 for corpus generation and the runner

## Quick Start

```bash
# 1. Generate the corpus (converts hex test data to binary)
npm run fuzz:corpus

# 2. Build the fuzz configuration
npm run build:fuzz

# 3. Run the fuzzer
npm run fuzz
```

## Building the Fuzzing Corpus

The fuzzer needs binary input files. The unit test data is stored as hex strings in `.dat` files. Run the corpus builder to convert them:

```bash
npm run fuzz:corpus
```

This reads from `UnitTest/SmartViewTestData/In/*.dat` and writes binary files to `fuzz/corpus/`.
Malformed hex input stops generation with the source filename instead of writing
a partial seed. Regenerating seeds preserves additional corpus entries discovered
by previous fuzzing runs.

> **Note:** You must run this before fuzzing. The corpus directory won't exist until you do.

## Building the Fuzz Configuration

### From Command Line

```bash
npm run build:fuzz
```

### From Visual Studio

1. Open `MFCMapi.sln` in Visual Studio 2026
2. Select **Fuzz** from the Solution Configurations dropdown
3. Build the solution

## Running the Fuzzer

### From VS Code

1. Run `pwsh .\fuzz\Build-FuzzingCorpus.ps1` first (if you haven't already)
2. Open the Run and Debug panel (Ctrl+Shift+D)
3. Select "Fuzz (x64)" or "Fuzz (x86)" from the configuration dropdown
4. Press F5 to start

The fuzzer runs for 60 seconds by default.

To change the runtime in the debug panel, edit the selected fuzz entry in `.vscode/launch.json` and update the `"-MaxTotalTime", "60"` arguments.

### From Command Line

```bash
npm run fuzz
# or
npm run fuzz:x86
```

To run longer or shorter from command line:

```bash
npm run fuzz:x64 -- -MaxTotalTime 300
npm run fuzz:x86 -- -MaxTotalTime 120
```

Use `-MaxTotalTime 0` to run without a total time limit.

### From Visual Studio

1. Open `MFCMapi.sln` in Visual Studio
2. Select the **Fuzz** configuration and **x64** or **Win32** platform
3. Press F5 to run

## Artifacts

When the fuzzer discovers a crash or hang, it saves the input that caused it to `fuzz/artifacts/`. These files can be used to reproduce and debug the issue.

To replay a single saved input using the matching architecture:

```powershell
.\scripts\run-fuzz.ps1 -Arch x64 -CorpusPath 'fuzz\artifacts\crash-<hash>' `
  -AdditionalArgs '-runs=1', '-timeout=60', '-rss_limit_mb=4096'
```

The runner creates the artifact directory if necessary and propagates the
fuzzer's failure exit code. Each input is tested against all enabled Smart View
parsers; a report may require debugging to identify the failing parser.

Keep reproducing inputs in `UnitTest/SmartViewTestData/In` with parser-specific
regression tests or matching expected output in `UnitTest/SmartViewTestData/Out`
so they also seed later fuzzing runs. For offset-wraparound findings, validate the
regression on x86 as well as x64; a 32-bit offset can wrap where a 64-bit offset
does not.

## GitHub Actions runs

[Nightly fuzzing](../.github/workflows/fuzz.yml) runs daily at 07:23 UTC on the
default branch. Once the workflow is on the default branch, it can also be started
from the Actions tab with **Run workflow**, including against another branch.
Opening, updating, or reopening a PR does not start fuzzing.
It builds the Fuzz configuration for x64 and x86 and runs each architecture for
the selected runtime. **Run workflow** accepts **runtime_seconds**, a whole number
from **1 to 18,000** (up to five hours), defaulting to **3,600**. Scheduled runs
always use 3,600 seconds. For example, enter **300** for five minutes per
architecture. Invalid values fail validation before the build.

Each run stops at its first finding. The fuzzing step timeout is the selected
runtime rounded up to minutes plus five minutes, within a six-hour job timeout
that also covers setup, the build, and uploads. A single input is limited to
60 seconds and libFuzzer's RSS limit is set to 4096 MB. Corpus initialization can
make very short runs take longer than the selected runtime.

The build and runner select a Visual Studio installation containing both
Spectre-mitigated MFC and AddressSanitizer. The workflow checks these prerequisites
before compiling. If a hosted image lacks either component, that step fails with
the required component IDs; it does not attempt to modify Visual Studio or
misreport the setup failure as a parser finding.

Each architecture restores its previous corpus from the GitHub Actions cache,
then adds the current checked-in seeds. The updated corpus is saved even when
fuzzing fails, so later runs can retain coverage progress. Caches are best-effort:
if one expires or is evicted, the run starts from the checked-in seeds again.

Runs upload the fuzzer log, any crash/timeout/OOM inputs, and the matching
executable and PDBs as artifacts retained for 14 days. Download findings promptly
and reproduce them against the recorded commit or downloaded binary with the
matching Visual Studio sanitizer runtime available.

A finding fails the workflow; build and infrastructure failures also remain
workflow failures. For nightly and manual runs, a separate reporting job creates
ordinary GitHub issues labeled **bug** and assigned to
**stephenegriffin** for saved crash, timeout, OOM, or leak inputs. Setup failures
without a saved reproducer do not create parser bugs.

Each issue includes the commit, affected architectures, run link, replay command,
and reproducer bytes in hex when the input is at most 16 KiB. Larger inputs remain
in the downloadable artifacts. Logs, artifacts, and bug reports are public.

Reports are deduplicated by finding type and input SHA-256, including across x64
and x86. Later runs add a comment to the existing issue; a recurrence after closure
reopens it. Different inputs can still represent the same underlying parser bug
and may need manual consolidation. Only the reporting job receives issue-write
permission; the fuzzing jobs remain read-only.

To test the corpus builder and runner's input validation locally:

```powershell
.\fuzz\Test-FuzzingScripts.ps1
node --test .\fuzz\report-findings.test.cjs
```
