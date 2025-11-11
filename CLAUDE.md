# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is a CLI tool that converts hotel booking data from Edelweiss Excel format to TravelLine Excel format. The tool reads Excel files with Russian headers, parses booking entries, and outputs formatted Excel files ready for TravelLine import.

## Common Commands

```bash
# Run the converter
bun run src/index.ts convert -i input.xlsx -o output.xlsx

# Or use the shorthand
bun start convert -i input.xlsx -o output.xlsx

# Read from stdin, write to stdout
cat input.xlsx | bun start > output.xlsx

# Lint the codebase
bun run lint

# Auto-fix linting issues
bun run lint:fix
```

## Architecture

The codebase is organized into modular libraries under `src/lib/`:

### `src/lib/edelweiss/`
Handles reading and parsing Edelweiss booking Excel files:
- **reader.ts** - Finds headers and reads raw booking data from Excel workbooks
- **parser.ts** - Converts raw Excel rows into typed `EdelweissBooking` objects
- **types.ts** - TypeScript interfaces matching Russian Excel headers
- **utils.ts** - Date parsing and night calculation helpers

Key concept: The reader scans the workbook to find the starting position of headers (`№`, `Бронь`, `Создано`, `Номер`, `Плательщик`, `Организация`), then parses rows from that position.

### `src/lib/travelline/`
Handles conversion to TravelLine format and Excel output:
- **converter.ts** - Transforms `EdelweissBooking` objects into `TravelLineBooking` objects
- **writer.ts** - Writes bookings to Excel in TravelLine import format
- **types.ts** - TypeScript interfaces for TravelLine output with required column order (`TRAVELLINE_COLUMN_ORDER`)
- **utils.ts** - Name parsing (Russian full names), sanitization, and date/time formatting

Key concept: TravelLine requires specific column order and Russian headers with `(*)` markers for required fields. The `TRAVELLINE_COLUMN_ORDER` constant defines this exact order.

### `src/index.ts`
CLI entry point using Commander.js:
- Reads input from file or stdin
- Configures conversion options (room category mapping, check-in/out times)
- Filters bookings (excludes organization bookings)
- Writes output to file or stdout

## Key Technical Details

- **Temporal API**: Uses `temporal-polyfill` for date/time handling (imported globally in index.ts)
- **Excel Processing**: Uses SheetJS (xlsx) library with Node.js compatibility shims for Bun
- **Name Parsing**: Handles Russian full names (Фамилия Имя Отчество) with sanitization to remove asterisks and extra whitespace
- **Room Mapping**: Configurable `roomCategoryMapper` function in index.ts for mapping room numbers to categories

## Code Style

- Use `undefined` instead of `null` for optional/missing values
- Import ordering: type imports first, then built-ins, then external modules, then local imports
- Use `import type { ... }` syntax, not `import { type ... }`
- Separate import groups with blank lines
- Use Biome for linting (not ESLint/Prettier)

## Data Formats

**Edelweiss dates**: `DD.MM.YY` format (e.g., "30.11.25")
**TravelLine dates**: `YYYY-MM-DD HH:mm:ss` format (e.g., "2025-11-30 14:00:00")

**Required TravelLine fields**: bookingNumber, checkInDateTime, checkOutDateTime, roomCategory, ratePlan, adults, cost, currency, guestLastName
