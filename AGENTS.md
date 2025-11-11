# Repository Guidelines

## Project Structure & Module Organization
Source lives under `src/`. `src/index.ts` hosts the Bun CLI that orchestrates I/O, spreadsheet parsing, and module wiring. Domain logic is split into `src/lib/edelweiss` (sheet detection and booking extraction) and `src/lib/travelline` (payload shaping and XLSX writing). Tooling metadata sits at the root (`package.json`, `tsconfig.json`, `biome.json`), while generated artifacts (e.g., XLSX exports) should stay outside the repo or under a temporary `out/` folder ignored by Git.

## Build, Test, and Development Commands
- `bun install` — install Bun runtime dependencies.
- `bun run start -- --input ./fixtures/sample.xlsx --output ./out/bookings.xlsx` — run the converter via the packaged script; omit `--output` to stream XLSX to stdout.
- `bun run src/index.ts -i ./fixtures/sample.xlsx | hexdump -C | head` — quick sanity check when piping binary output through other tools.
- `bun run lint` / `bun run lint:fix` — run Biome in check or fix mode; always lint before opening a PR.

## Coding Style & Naming Conventions
TypeScript is compiled in strict mode with Bun’s ESM loader; keep files as `.ts` modules and prefer named exports (Biome enforces `noDefaultExport`). Formatting is auto-managed by Biome: tabs for indentation, 100-character lines, single quotes, trailing commas disabled. Keep commander option names kebab-cased, constant maps in `UPPER_SNAKE_CASE`, and helper files camel-cased (e.g., `roomCategoryMapper.ts`).

## Testing Guidelines
There is no historical test suite, so add targeted unit tests next to the code you touch (e.g., `src/lib/travelline/generateTravelLineBookings.test.ts`). Use `bun test path/to/file.test.ts` locally, keeping fixtures small XLSX samples under `fixtures/`. Tests should cover header detection, booking filtering, and currency/time overrides; document any new inputs in README when behavior changes. Aim for scenario-based assertions rather than brittle snapshot output.

## Commit & Pull Request Guidelines
Git history follows Conventional Commits (`feat:`, `refactor:`). Keep subjects under 72 characters, describe scope (e.g., `feat: add custom checkout window`). Each PR should include: purpose summary, CLI usage example, linked issue (if any), and validation notes (`bun run start`, `bun run lint`, tests). Provide before/after context for generated XLSX behavior and mention any schema changes or new CLI flags.
