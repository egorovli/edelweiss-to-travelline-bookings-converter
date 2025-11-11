import type { RawTravelLineBooking } from './types.ts'

import ExcelJS from 'exceljs'

import { TRAVELLINE_COLUMN_ORDER } from './types.ts'
import { sanitizeTariff } from './utils.ts'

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

function toPoints(width: number): number {
	return Math.round(width / 5.8)
}

/**
 * Column width configuration for TravelLine columns
 * Widths are in Excel character units (approximate)
 */
const COLUMN_WIDTHS: Record<string, number> = {
	'Номер бронирования (*)': toPoints(100),
	'Дата и время заезда (*)': toPoints(100),
	'Дата и время выезда (*)': toPoints(100), // Increased from 20 to fit text
	'Категория номера (*)': toPoints(80),
	'Тарифный план (*)': toPoints(75),
	'Количество взрослых (*)': toPoints(75), // Increased from 12 to fit long header text
	'Количество детей': toPoints(75), // Increased from 12 to fit text
	'Стоимость (*)': toPoints(80),
	'Валюта (*)': toPoints(65),
	'Оплачено': toPoints(80),
	'Фамилия гостя (*)': toPoints(80),
	'Имя гостя': toPoints(80),
	'Отчество гостя': toPoints(80),
	'Гражданство гостя': toPoints(80), // Increased from 15 to fit text
	'Телефон гостя': toPoints(80),
	'EMail гостя': toPoints(80)
}

/**
 * Modern color palette for Excel styling
 */
const COLORS = {
	dataRowEmpty: 'FFFFFEF0', // Very light yellowish pastel for rows with empty values
	// Header colors - modern dark blue gradient
	headerBg: 'FF2C3E50', // Dark slate blue
	headerText: 'FFFFFFFF', // White
	headerBorder: 'FF1A252F', // Darker border

	// Data row colors - alternating for readability
	dataRowEven: 'FFFFFFFF', // White
	dataRowOdd: 'FFF8F9FA', // Very light gray
	dataBorder: 'FFE1E4E8', // Light gray border

	// Accent colors
	accent: 'FF3498DB', // Modern blue
	accentLight: 'FFEBF5FB' // Very light blue
} as const

/**
 * Typography configuration
 */
const TYPOGRAPHY = {
	headerFont: 'Helvetica Neue',
	dataFont: 'Helvetica Neue',
	headerSize: 11,
	dataSize: 10
} as const

/**
 * Get number format for a column
 */
function getNumberFormat(columnName: string): string | undefined {
	if (columnName === 'Дата и время заезда (*)' || columnName === 'Дата и время выезда (*)') {
		// Format: date and time without seconds (e.g., "2024-01-15 14:30")
		return 'yyyy-mm-dd hh:mm'
	}
	if (columnName === 'Стоимость (*)' || columnName === 'Оплачено') {
		return '#,##0.00'
	}
	if (columnName === 'Количество взрослых (*)' || columnName === 'Количество детей') {
		return '0'
	}
	return undefined
}

/**
 * Writes TravelLine bookings to Excel file or stdout with formatting
 *
 * @param bookings Iterable of RawTravelLineBooking objects
 * @param options Write options
 */
export async function writeTravelLineBookings(
	bookings: Iterable<RawTravelLineBooking>,
	options: WriteTravelLineBookingsOptions = {}
): Promise<void> {
	const { outputPath, sheetName = 'Лист1' } = options

	// Collect bookings into array
	const bookingsArray: RawTravelLineBooking[] = []
	for (const booking of bookings) {
		bookingsArray.push(booking)
	}

	if (bookingsArray.length === 0) {
		throw new Error('No bookings to write')
	}

	// Create workbook and worksheet
	const workbook = new ExcelJS.Workbook()
	const worksheet = workbook.addWorksheet(sheetName)

	// Configure columns with widths
	worksheet.columns = TRAVELLINE_COLUMN_ORDER.map(
		columnName =>
			({
				header: columnName,
				key: columnName,
				width: COLUMN_WIDTHS[columnName] ?? 15
			}) as { header: string; key: string; width: number }
	)

	// Style header row with modern design
	const headerRow = worksheet.getRow(1)
	headerRow.font = {
		bold: true,
		size: TYPOGRAPHY.headerSize,
		name: TYPOGRAPHY.headerFont,
		color: { argb: COLORS.headerText }
	}
	headerRow.fill = {
		type: 'pattern',
		pattern: 'solid',
		fgColor: { argb: COLORS.headerBg }
	}
	headerRow.alignment = {
		vertical: 'middle',
		horizontal: 'center',
		wrapText: true
	}

	headerRow.height = 50

	// Apply modern borders to header row
	headerRow.eachCell({ includeEmpty: true }, cell => {
		cell.border = {
			top: { style: 'thin', color: { argb: COLORS.headerBorder } },
			left: { style: 'thin', color: { argb: COLORS.headerBorder } },
			bottom: { style: 'medium', color: { argb: COLORS.headerBorder } },
			right: { style: 'thin', color: { argb: COLORS.headerBorder } }
		}
	})

	// Apply number formats to columns
	for (let colIndex = 0; colIndex < TRAVELLINE_COLUMN_ORDER.length; colIndex++) {
		const columnName = TRAVELLINE_COLUMN_ORDER[colIndex]
		if (!columnName) {
			continue
		}
		const numFmt = getNumberFormat(columnName)
		if (numFmt) {
			const column = worksheet.getColumn(colIndex + 1)
			column.numFmt = numFmt
		}
	}

	// Add data rows with modern styling
	for (let rowIndex = 0; rowIndex < bookingsArray.length; rowIndex++) {
		const booking = bookingsArray[rowIndex]
		if (!booking) {
			continue
		}
		const isEvenRow = rowIndex % 2 === 0
		const rowData: unknown[] = []
		for (const column of TRAVELLINE_COLUMN_ORDER) {
			let value = booking[column]
			// Sanitize tariff name
			if (column === 'Тарифный план (*)' && typeof value === 'string') {
				value = sanitizeTariff(value)
			}
			// Handle date columns using Temporal API
			// Important: We treat timezone-naive date strings as UTC to avoid timezone shifts
			// ExcelJS stores dates internally and Excel displays them according to user's timezone
			// By using UTC, we ensure the exact time is preserved
			if (column === 'Дата и время заезда (*)' || column === 'Дата и время выезда (*)') {
				if (value instanceof Date) {
					// Convert Date to Temporal PlainDateTime using UTC components
					// This ensures we preserve the exact time without timezone conversion
					const temporalDateTime = Temporal.PlainDateTime.from({
						year: value.getUTCFullYear(),
						month: value.getUTCMonth() + 1,
						day: value.getUTCDate(),
						hour: value.getUTCHours(),
						minute: value.getUTCMinutes(),
						second: value.getUTCSeconds()
					})
					// Convert Temporal PlainDateTime to UTC Date for ExcelJS
					// Using Date.UTC ensures the time is stored exactly as specified
					const jsDate = new Date(
						Date.UTC(
							temporalDateTime.year,
							temporalDateTime.month - 1,
							temporalDateTime.day,
							temporalDateTime.hour,
							temporalDateTime.minute,
							temporalDateTime.second
						)
					)
					rowData.push(jsDate)
				} else if (typeof value === 'string') {
					// Parse date strings using Temporal API
					// Format: "yyyy-mm-dd hh:mm:ss" (timezone-naive)
					try {
						// Try parsing as ISO-like format first
						const isoLikeString = value.replace(' ', 'T')
						const temporalDateTime = Temporal.PlainDateTime.from(isoLikeString)
						// Convert Temporal PlainDateTime to UTC Date for ExcelJS
						// Using Date.UTC ensures the exact time is preserved without timezone shifts
						const jsDate = new Date(
							Date.UTC(
								temporalDateTime.year,
								temporalDateTime.month - 1,
								temporalDateTime.day,
								temporalDateTime.hour,
								temporalDateTime.minute,
								temporalDateTime.second
							)
						)
						rowData.push(jsDate)
					} catch {
						// If parsing fails, try manual parsing with Temporal
						const dateMatch = value.match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2}):(\d{2})$/)
						if (
							dateMatch?.[1] &&
							dateMatch[2] &&
							dateMatch[3] &&
							dateMatch[4] &&
							dateMatch[5] &&
							dateMatch[6]
						) {
							const year = Number.parseInt(dateMatch[1], 10)
							const month = Number.parseInt(dateMatch[2], 10)
							const day = Number.parseInt(dateMatch[3], 10)
							const hour = Number.parseInt(dateMatch[4], 10)
							const minute = Number.parseInt(dateMatch[5], 10)
							const second = Number.parseInt(dateMatch[6], 10)
							const temporalDateTime = Temporal.PlainDateTime.from({
								year,
								month,
								day,
								hour,
								minute,
								second
							})
							// Convert Temporal PlainDateTime to UTC Date for ExcelJS
							// Using Date.UTC ensures the exact time is preserved
							const jsDate = new Date(
								Date.UTC(
									temporalDateTime.year,
									temporalDateTime.month - 1,
									temporalDateTime.day,
									temporalDateTime.hour,
									temporalDateTime.minute,
									temporalDateTime.second
								)
							)
							rowData.push(jsDate)
						} else {
							// Keep as string if format doesn't match
							rowData.push(value)
						}
					}
				} else {
					rowData.push(value ?? '')
				}
			} else if (
				(column === 'Стоимость (*)' || column === 'Оплачено' || column === 'Валюта (*)') &&
				value === undefined
			) {
				// Leave monetary columns and currency empty if no data (undefined)
				// This prevents Excel from interpreting them as 0 or showing currency when cost is empty
				rowData.push(undefined)
			} else {
				rowData.push(value ?? '')
			}
		}
		const row = worksheet.addRow(rowData)

		// Check if row should be highlighted (empty cost, paid, or any name part)
		const cost = booking['Стоимость (*)']
		const paid = booking['Оплачено']
		const lastName = booking['Фамилия гостя (*)']
		const firstName = booking['Имя гостя']
		const middleName = booking['Отчество гостя']

		const isEmpty =
			cost === undefined ||
			cost === null ||
			paid === undefined ||
			paid === null ||
			!lastName ||
			lastName === '' ||
			!firstName ||
			firstName === '' ||
			!middleName ||
			middleName === ''

		// Apply modern styling to data rows
		// Use light gray background if any required field is empty, otherwise use alternating colors
		const rowBgColor = isEmpty
			? COLORS.dataRowEmpty // Light gray for rows with empty values
			: isEvenRow
				? COLORS.dataRowEven
				: COLORS.dataRowOdd

		row.fill = {
			type: 'pattern',
			pattern: 'solid',
			fgColor: { argb: rowBgColor }
		}

		// Apply modern borders and alignment to data rows
		row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
			cell.border = {
				top: { style: 'thin', color: { argb: COLORS.dataBorder } },
				left: { style: 'thin', color: { argb: COLORS.dataBorder } },
				bottom: { style: 'thin', color: { argb: COLORS.dataBorder } },
				right: { style: 'thin', color: { argb: COLORS.dataBorder } }
			}

			// Apply appropriate alignment based on column type
			const columnName = TRAVELLINE_COLUMN_ORDER[colNumber - 1]
			if (columnName) {
				if (
					columnName === 'Стоимость (*)' ||
					columnName === 'Оплачено' ||
					columnName === 'Количество взрослых (*)' ||
					columnName === 'Количество детей'
				) {
					// Right-align numbers
					cell.alignment = { horizontal: 'right', vertical: 'middle' }
				} else if (
					columnName === 'Дата и время заезда (*)' ||
					columnName === 'Дата и время выезда (*)'
				) {
					// Center-align dates
					cell.alignment = { horizontal: 'center', vertical: 'middle' }
				} else {
					// Left-align text
					cell.alignment = { horizontal: 'left', vertical: 'middle' }
				}
			}

			// Apply modern font styling
			cell.font = {
				name: TYPOGRAPHY.dataFont,
				size: TYPOGRAPHY.dataSize,
				color: { argb: 'FF2C3E50' } // Dark text for readability
			}
		})

		// Set row height
		row.height = 20
	}

	// Freeze header row
	worksheet.views = [
		{
			state: 'frozen',
			ySplit: 1
		}
	]

	// Write to file or stdout
	if (outputPath) {
		await workbook.xlsx.writeFile(outputPath)
	} else {
		// Write to stdout as buffer
		const buffer = await workbook.xlsx.writeBuffer()
		// ExcelJS returns a Buffer, write it directly to stdout
		process.stdout.write(Buffer.from(buffer))
	}
}
