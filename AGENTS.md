# SheetPdf — Agent & Contributor Guide

SheetPdf is a pure C# (`.NET 8 LTS` & `.NET 10`) library for reading/writing Excel (`.xlsx`) and generating PDF (`ISO 32000`) with built-in TrueType (`.ttf`/`.ttc`) Unicode support, zero external NuGet dependencies, and `MPL-2.0` licensing.

## Hard Constraints
- 100% pure C# on the .NET BCL only. Never add external NuGet dependencies or native binaries.
- Multi-target `net8.0;net10.0` with `TreatWarningsAsErrors=true`.
- Use `CultureInfo.InvariantCulture` (`CA1304`/`CA1305`), always use `{}` on `if`/`for`/`while` (`IDE0011`), and write XML docs for every `public` API.
- Keep all code, comments, commit messages, README, and release notes in plain, honest, modest English. Never use marketing buzzwords (*enterprise, blazing-fast, production-ready*).

## Engineering Principles
- **Correctness before speed.** Never keep a faster path or cache with unexplained OpenXML schema violations, formula drift, or PDF layout regressions.
- **Keep it minimal — no slop.** Do not settle for the first design that compiles. Avoid fragile single-case patches, dead code, and unnecessary abstraction layers.
- **Small, understandable steps.** Change one function or ~30–60 lines per turn. Explain the flow and *why* it is designed that way before moving on. Never keep code the maintainer cannot explain.
- **Comment *why* beside the code.** Prefer compact inline comments where OOXML element ordering, TrueType binary offsets, cache bounds, or memory choices are non-obvious, rather than adding separate design docs.
- **Keep public APIs narrow.** Only expose clean facades in `namespace SheetPdf` (`SheetTemplate`, `ExcelExporter`, `ExcelImporter`, `PdfDocument`, `ExcelToPdfConverter`); callers must not depend on `OpenXml` or `Pdf` internals.
- **Do not pile up permanent flags.** Avoid adding boolean options to work around specific edge cases; fix the single main path cleanly.
- **Protect existing paths.** Changes must not break template binding, repeating rows/blocks, streaming flush, `ExcelExporter`/`ExcelImporter`, TrueType subsetting, or `ExcelToPdfConverter`.

## Repository Layout
- `src/SheetPdf/`: library source (OpenXML, Template, Bridge, PDF/TrueType codecs, Public facades).
- `tests/SheetPdf.Tests/`: xUnit unit, stress, concurrency, and architecture tests.
- `benchmarks/SheetPdf.Benchmarks/`: zero-dependency performance benchmarks (`--quick` for smoke runs).
- `samples/golden/`: golden `.xlsx` test templates.
- `docs/`: `ARCHITECTURE.md`, `SPEC.md`, `ROADMAP.md`, `PLAN.md`, and `assets/`.

## Workflow & Git Discipline
- Before editing files, summarize the plan (<= 5 lines) and wait for explicit `"ok"`.
- Never run `git commit`, `git push`, `git merge`, or `git tag` without explicit `"ok"`.
- Branch from `develop`, merge back with `--no-ff`, and keep all `feat/*`, `refactor/*`, `docs/*` branches. Merge `develop` -> `main` only when releasing (or updating root docs).
- Validate every code change with `dotnet build` and `dotnet test` (0 warnings, 0 errors; both `net8.0` and `net10.0` in CI on Windows and Linux).
