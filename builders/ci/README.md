# Generated macro compile gates

From the repository root, with Docker installed (Linux amd64 tool image; no host
Java, .NET, LibreOffice, CAD applications, cargo, or Rust required):

```sh
export TMPDIR=/var/home/ray/builds/fixtures-lead/vbagate/tmp
bash builders/ci/run.sh grammar
bash builders/ci/run.sh libreoffice
bash builders/ci/run.sh proof
```

`run.sh` builds/caches the pinned tool image. `BUILDERS_CI_CACHE` defaults to
`$TMPDIR/fixture-compile-cache`; set it to reuse a different download/compiler
cache. Input files are optional: `grammar.sh [macro.bas [rule.vb [solidedge.ps1 [repro.ps1 [FixtureBuilder-SolidEdge.vb]]]]]` and
`libreoffice.sh [macro.bas]`. Paths must be visible in the container; the checkout,
TMPDIR, and cache are mounted at their original absolute paths. The checkout is
read-only. Each direct script is also a one-command gate on a machine with the
pinned tools installed. All scratch files live beneath TMPDIR.

CI runs all builder tests in four `builders-unit` matrix shards, then the required
`builders` job runs `proof.sh`:
positive compilation and negative controls for both VBA gates, plus a Roslyn
negative control. The checkout uses the existing workflow's event-SHA pattern.
CI itself needs no Docker daemon inside its job container. `builders` runs even
when a dependency fails and explicitly requires the combined unit-shard result
to be successful before running the proof. The required names `ci / test` and
`ci / builders` stay unchanged. Matrix fail-fast is disabled so every shard runs.

`python3 builders/ci/unit.py --shard 0 --shards 4` runs one shard. Sorted
`test*.py` files are assigned by index modulo the shard count; `--list` prints
that partition. No test files are excluded, and each file runs once.

## Unit-test setup

The SolidWorks round-specific and API test classes generate their unchanged
artifacts and compile the Python front end once per class. Every test executes
that code with fresh globals and receives a separate artifact mapping; mutable
mock state is never shared. Class teardown releases the cached source and code.
Tests that emit changed specifications or compare repeated generation still
call the emitter directly.

The fake-home generation regression uses the configured temporary directory.
Set `TMPDIR` to a writable directory outside your home for the unit suite; the
regression creates its own synthetic home beneath it.

## What is checked

* `grammar.sh`: Rubberduck VBA lexer/parser, start rule through EOF, every lexer
  and parser diagnostic fatal. Java implements the grammar's semantic predicate
  helpers; only the C# `contextSuperClass` integration options are removed.
  Rubberduck's editor grammar accepts some keywords as identifiers, so a parse
  tree listener additionally rejects reserved declaration names (MS-VBAL 3.3.5.2).
  Member names such as `stream.Type` remain legal. Roslyn then **compiles** the
  entire Inventor rule using VB 10 syntax, with its options/imports outside a stub class and the
  iLogic body inside it. Only the three known `AddReference` directives are
  consumed; unknown references fail. `ThisApplication` is Object; the unavailable
  .NET Framework JSON serializer has a compile-only stub. Standard .NET/VB
  names, syntax, types and all error diagnostics are checked. The compile step executes nothing; the smoke run below does.
  The iLogic rule is compiled as Inventor 2016 compiles it: against the .NET Framework 4.5 reference assemblies
  (`Microsoft.NETFramework.ReferenceAssemblies.net45` 1.0.3, fetched by hash) instead of .NET 8, with iLogic's default
  imports only (`System`, `System.Math`, `System.Collections`, `Microsoft.VisualBasic`; no `System.Linq` unless the rule
  imports it) and the real `MsgBox`/`InputBox` signatures from `Microsoft.VisualBasic`. Builder 2026.12.01.1 passed the old
  check but failed in Inventor 2016 (`Contains` on an array, `Concat` on a List); `proof.sh` keeps that case as a negative
  control.
  After the compile, `Compile.dll --smoke rule.vb` **runs** the rule's `Main()` on .NET 8 with every `FIXTURE_*` variable
  unset, against a small stub Inventor written in VB (`SoftwareVersion` 2016, add-in lookup, file manager without
  templates, options, `Documents.Add`); `InputBox` returns a temporary folder and `MsgBox` records its text. The run
  passes when it reaches the stub's first document creation or ends in a deliberate "Stopped before recipe 1" message,
  and fails on anything else: an exception from `Main()` or a message carrying an unexpected exception text. This catches
  start-up errors the compile cannot (builder 2026.12.01.1 read an unset variable through `CStr(...).Trim()` and threw
  `NullReferenceException` for every user); `proof.sh` recreates that read and expects the smoke run to fail. Add a stub
  member only when the rule touches it before its first modelling call.
* `libreoffice.sh`: starts an isolated `soffice --headless` over a private UNO
  pipe, inserts the macro into a document Basic module with `Option VBASupport
  1`, and invokes a newly appended inert function returning a random sentinel.
  LibreOffice compiles the whole module before invoking this function. A missing
  sentinel, UNO exception, crash or timeout fails; merely loading text cannot
  pass. Neither `main` nor any CAD procedure is executed.

The LibreOffice compile copy removes exported `Attribute` metadata and numeric
line labels, replaces `As/Is SldWorks.*` types with Object (excluding strings and
comments), and supplies an Object `Application` host stub. LO 7.4 otherwise
misbinds mixed numeric/named labels and reports a duplicate label at `GoTo Fatal`.
The VBA grammar gate parses the original numbered source without these changes.
No statements, procedures or method calls are removed from the LO copy. This is a
portability/compiler smoke test; it cannot certify SolidWorks/Inventor COM calls,
CAD geometry or the actual proprietary VBA compiler.

`proof.sh` first requires current files to pass. It restores both old `close`
declarations/references in a temporary copy, requires **exit 1** from each gate,
and checks the diagnostic (timeouts or missing tools cannot satisfy the proof).
Malformed VBA and VB.NET controls additionally exercise syntax rejection at EOF.

## Real VBA compiler (before shipping any .bas)

The gates above run on Linux and cannot use Microsoft's VBA compiler. VBA compiles
on demand: a test that runs one entry point compiles only the procedures it
touches, so an error such as "Expected array" in another procedure passes unseen.
Before a `.bas` builder goes to volunteers, run the full compile on a Windows
machine with 64-bit Excel:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File builders\ci\vba-full-compile.ps1 -Dir <folder with the .bas files>
```

It turns `CompileOnDemand` off (and restores it), imports each module into a fresh
workbook, appends an empty procedure to that same module and runs it, so VBA
compiles every procedure of the module. `As`/`Is` host types (SolidWorks,
Inventor, Solid Edge) become Object and `Application.SldWorks` is reached late, so
early-bound modules compile outside their host. One line per module, OK or FAIL;
the exit status is the number of failing modules. Check it with a known-bad module:
a negative control must FAIL. This step is manual because CI has no Windows runner.

## Pins, downloads and licenses

* SDK image: `mcr.microsoft.com/dotnet/sdk:8.0.408-bookworm-slim` at
  `sha256:8ab06772f296ed5f541350334f15d9e2ce84ad4b3ce70c90f2e43db2752c30f6`.
  .NET SDK 8.0.408, Roslyn VB 4.11.0-3.24554.2 (`bc1c3011`), MIT. Roslyn is
  referenced from the SDK, not NuGet; `NuGet.Config` clears package sources.
* Rubberduck grammar commit `fae50adab188126a5e7d2a1cefc3328cc18af482`:
  [lexer](https://github.com/rubberduck-vba/Rubberduck/blob/fae50adab188126a5e7d2a1cefc3328cc18af482/Rubberduck.Parsing/Grammar/VBALexer.g4),
  [parser](https://github.com/rubberduck-vba/Rubberduck/blob/fae50adab188126a5e7d2a1cefc3328cc18af482/Rubberduck.Parsing/Grammar/VBAParser.g4).
  Both headers explicitly say **GPL-3.0-or-later**. Downloaded to the tooling
  cache; grammar and generated parser are not added to builders/dist or shipped
  in volunteer macros. Checksums:
  lexer `a0a024411354a5b45bd5d7a830f525bbc067682ec8374864bc8c4059632d04e1`;
  parser `5b89ac87a044c48f512d1d56c8a669a463707341c3f0ecb77745c47af1231d25`.
* [ANTLR 4.9.3](https://www.antlr.org/download/antlr-4.9.3-complete.jar), BSD-3-Clause,
  SHA256 `afcd40946d3de4d81e28d7c88d467289e0587285d27adb172aecc5494a17df36`.
  This version supports the upstream grammar's EOF statement rules; ANTLR 4.13.2
  rejects their EOF-containing closure when generating the parser. Grammar rules
  have not been weakened to accommodate a newer tool.
* [Debian bookworm snapshot 2025-03-26T00:00:00Z](https://snapshot.debian.org/archive/debian/20250326T000000Z/):
  OpenJDK `17.0.14+7-1~deb12u1` (GPL-2.0 with Classpath exception), Python
  `3.11.2-1+b1` (PSF), `python3-uno` and `libreoffice-writer`
  `4:7.4.7-1+deb12u7` (LibreOffice 7.4.7.2; MPL-2.0, including Apache-2.0 material;
  individual bundled dependencies have their own licenses), Node
  `18.19.0+dfsg-6~deb12u2` (MIT). Debian's signed InRelease and package-index hashes
  verify all .deb downloads and freeze transitive dependency versions. Only
  metadata expiry is disabled for the historical snapshot; authentication stays
  enabled. Package copyright files are installed under `/usr/share/doc/`.
* [actions/cache v4.2.3](https://github.com/actions/cache/tree/5a3ec84eff668545956fd18022155c47e93e2684),
  MIT, pinned to commit `5a3ec84eff668545956fd18022155c47e93e2684`.

CI caches verified grammar/JAR downloads, compiled parser/Roslyn artifacts keyed
by their inputs, and .deb archives. The runner caches the digest-pinned SDK
image. Parser/compile scratch is discarded; every macro is parsed/compiled each
run. Bootstrap installs pinned Debian Node before the JS cache action, then
restores the remaining tool cache. A warm run avoids compiler generation and
network package downloads. The 15-minute job timeout includes cold tool setup;
the proof suite is bounded and normally takes about a minute plus setup/tests.

Solid Edge is compiled by the same Roslyn gate. It extracts the single-quoted
PowerShell here-string and compiles the complete embedded module with
`LanguageVersion.VisualBasic10`. All Solid Edge references are late-bound Object;
the Framework-only Marshal.GetActiveObject/GetTypeLibName, TypeLibConverter,
ITypeLibImporterNotifySink and importer enums, plus the JSON serializer, have
compile-only signature stubs on .NET 8. All stubs throw if invoked; no conversion
or COM execution is claimed. No CAD methods execute. The proof suite rejects both a malformed
Solid Edge procedure and VB14 string interpolation under this VB10 gate.

The Solid Edge repro-pair generator (`builders/solidedge/repro/build_repro.ps1`) goes through the same gate as a
fourth input. Besides its VB module, it carries a C# helper in a second here-string (`$privacy = @'`), which the
gate compiles with `LanguageVersion.CSharp5`, the compiler of Windows PowerShell 5.1. The proof suite rejects a
malformed VB procedure, a malformed C# class and C# 6 syntax in that script.
