import type { EdelweissBooking, RawEdelweissBooking, WorksheetLocation } from './types.ts'

import * as XLSX from 'xlsx'

import { EXPECTED_HEADERS } from './types.ts'
import { parseBookingRow } from './parser.ts'

/**
 * Checks if a row starting at a given column index matches the expected headers
 */
function matchesHeaders(row: string[], startCol: number): boolean {
	for (let i = 0; i < EXPECTED_HEADERS.length; i++) {
		const cellValue = String(row[startCol + i] || '').trim()
		const expectedHeader = EXPECTED_HEADERS[i]?.trim()

		if (!expectedHeader || cellValue !== expectedHeader) {
			return false
		}
	}
	return true
}

/**
 * Finds the worksheet and starting row/column that contains the expected headers
 */
export function findWorksheetWithHeaders(workbook: XLSX.WorkBook): WorksheetLocation | undefined {
	for (const sheetName of workbook.SheetNames) {
		const worksheet = workbook.Sheets[sheetName]
		if (!worksheet) {
			continue
		}

		// Convert worksheet to array of arrays for easier searching
		const data = XLSX.utils.sheet_to_json<string[]>(worksheet, {
			header: 1,
			defval: ''
		}) as string[][]

		// Search through rows
		for (let rowIndex = 0; rowIndex < data.length; rowIndex++) {
			const row = data[rowIndex]
			if (!row || row.length === 0) {
				continue
			}

			// Search through columns in this row
			for (let colIndex = 0; colIndex <= row.length - EXPECTED_HEADERS.length; colIndex++) {
				if (matchesHeaders(row, colIndex)) {
					return {
						worksheetName: sheetName,
						startRow: rowIndex,
						startColumn: colIndex
					}
				}
			}
		}
	}

	return undefined
}

/**
 * Options for reading Edelweiss bookings from Excel
 */
export interface ReadEdelweissBookingsOptions {
	/**
	 * Workbook to read from
	 */
	workbook: XLSX.WorkBook

	/**
	 * Worksheet location information
	 * If not provided, will attempt to find automatically
	 */
	location?: WorksheetLocation
}

/**
 * Reads Edelweiss bookings from an Excel workbook
 *
 * @param options Read options
 * @returns Array of parsed Edelweiss bookings
 */
export function readEdelweissBookings(options: ReadEdelweissBookingsOptions): EdelweissBooking[] {
	const { workbook, location: providedLocation } = options

	// Find location if not provided
	let location = providedLocation
	if (!location) {
		location = findWorksheetWithHeaders(workbook)
		if (!location) {
			throw new Error(
				`Could not find worksheet with expected headers: ${EXPECTED_HEADERS.join(', ')}`
			)
		}
	}

	// Extract data rows
	const worksheet = workbook.Sheets[location.worksheetName]
	if (!worksheet) {
		throw new Error(`Worksheet "${location.worksheetName}" not found`)
	}

	const data = XLSX.utils.sheet_to_json<string[]>(worksheet, {
		header: 1,
		defval: ''
	}) as string[][]

	const headerRow = data[location.startRow]
	if (!headerRow) {
		throw new Error('Header row not found')
	}

	// Find additional column indices by searching for their headers in the header row
	// These columns may be at different positions depending on the file structure
	const findColumnIndex = (headerText: string): number | undefined => {
		for (let col = 0; col < headerRow.length; col++) {
			const cellValue = String(headerRow[col] || '').trim()
			if (cellValue === headerText) {
				return col
			}
		}
		return undefined
	}

	const genderCol = findColumnIndex('Пол')
	const adultsCol = findColumnIndex('ВЗР')
	const checkInCol = findColumnIndex('Заезд')
	const checkOutCol = findColumnIndex('Выезд')
	const nightsCol = findColumnIndex('Сут.')

	// Tariff and amount columns don't have headers, so we need to find them by position
	// They appear to be after the "Сут." column: tariff is 2 columns after Сут., amount is 3 columns after
	const tariffCol = nightsCol !== undefined ? nightsCol + 2 : undefined
	const amountCol = nightsCol !== undefined ? nightsCol + 3 : undefined

	// Extract all data rows and parse them
	const bookings: EdelweissBooking[] = []
	const dataRows = data.slice(location.startRow + 1)

	for (const row of dataRows) {
		if (!row || row.length === 0) {
			continue
		}

		// Build raw booking object
		// All columns are relative to their found positions in the header row
		const baseCol = location.startColumn
		const rawBooking: RawEdelweissBooking = {
			...(row[baseCol + 0] && { '№': row[baseCol + 0] }),
			...(row[baseCol + 1] && { 'Бронь': row[baseCol + 1] }),
			...(row[baseCol + 2] && { 'Создано': row[baseCol + 2] }),
			...(row[baseCol + 3] && { 'Номер': row[baseCol + 3] }),
			...(row[baseCol + 4] && { 'Плательщик': row[baseCol + 4] }),
			...(row[baseCol + 5] && { 'Организация': row[baseCol + 5] }),
			...(genderCol !== undefined && row[genderCol] && { 'Пол': row[genderCol] }),
			...(adultsCol !== undefined && row[adultsCol] && { 'ВЗР': row[adultsCol] }),
			...(checkInCol !== undefined && row[checkInCol] && { 'Заезд': row[checkInCol] }),
			...(checkOutCol !== undefined && row[checkOutCol] && { 'Выезд': row[checkOutCol] }),
			...(nightsCol !== undefined && row[nightsCol] && { 'Сут.': row[nightsCol] }),
			...(tariffCol !== undefined && row[tariffCol] && { tariff: row[tariffCol] }),
			...(amountCol !== undefined && row[amountCol] && { amountPaid: row[amountCol] })
		}

		// Parse to typed booking
		const booking = parseBookingRow(rawBooking)

		// Skip completely empty rows
		if (
			booking.rowNumber === undefined &&
			booking.bookingId === undefined &&
			booking.createdDate === undefined &&
			booking.roomNumber === undefined &&
			booking.payerName === undefined &&
			booking.organization === undefined &&
			booking.gender === undefined &&
			booking.adults === undefined &&
			booking.checkIn === undefined &&
			booking.checkOut === undefined &&
			booking.nights === undefined &&
			booking.tariff === undefined &&
			booking.amountPaid === undefined
		) {
			continue
		}

		bookings.push(booking)
	}

	return bookings
}
