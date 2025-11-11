import type { RawTravelLineBooking } from './types.ts'

import * as XLSX from 'xlsx'

import { TRAVELLINE_COLUMN_ORDER } from './types.ts'

/**
 * Options for writing TravelLine bookings to Excel
 */
export interface WriteTravelLineBookingsOptions {
	/**
	 * Output file path. If not provided, writes to stdout
	 */
	outputPath?: string

	/**
	 * Sheet name for the Excel file
	 * @default "Лист1"
	 */
	sheetName?: string
}

/**
 * Writes TravelLine bookings to Excel file or stdout
 *
 * @param bookings Iterable of RawTravelLineBooking objects
 * @param options Write options
 */
export async function writeTravelLineBookings(
	bookings: Iterable<RawTravelLineBooking>,
	options: WriteTravelLineBookingsOptions = {}
): Promise<void> {
	const { outputPath, sheetName = 'Лист1' } = options

	// Collect bookings into array (needed for XLSX)
	const bookingsArray: RawTravelLineBooking[] = []
	for (const booking of bookings) {
		bookingsArray.push(booking)
	}

	if (bookingsArray.length === 0) {
		throw new Error('No bookings to write')
	}

	// Create worksheet data with headers in correct order
	const worksheetData: unknown[][] = []

	// Add header row
	worksheetData.push([...TRAVELLINE_COLUMN_ORDER])

	// Add data rows in correct column order
	for (const booking of bookingsArray) {
		const row: unknown[] = []
		for (const column of TRAVELLINE_COLUMN_ORDER) {
			const value = booking[column]
			// Convert Date objects to strings
			if (value instanceof Date) {
				row.push(value.toISOString().replace('T', ' ').slice(0, 19))
			} else if (
				(column === 'Стоимость (*)' || column === 'Оплачено' || column === 'Валюта (*)') &&
				(value === null || value === undefined)
			) {
				// Leave monetary columns and currency empty if no data (undefined/null)
				// This prevents Excel from interpreting them as 0 or showing currency when cost is empty
				row.push(undefined)
			} else {
				row.push(value ?? '')
			}
		}
		worksheetData.push(row)
	}

	// Create workbook and worksheet
	const worksheet = XLSX.utils.aoa_to_sheet(worksheetData)
	const workbook = XLSX.utils.book_new()
	XLSX.utils.book_append_sheet(workbook, worksheet, sheetName)

	// Write to file or stdout
	if (outputPath) {
		XLSX.writeFile(workbook, outputPath)
	} else {
		// Write to stdout as buffer
		const buffer = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' })
		process.stdout.write(buffer)
	}
}
