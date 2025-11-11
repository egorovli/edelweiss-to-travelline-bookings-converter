import type { RawTravelLineBooking } from './types.ts'

import ExcelJS from 'exceljs'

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
 * Column width configuration for TravelLine columns
 * Widths are in Excel character units (approximate)
 */
const COLUMN_WIDTHS: Record<string, number> = {
	'Номер бронирования (*)': 20,
	'Дата и время заезда (*)': 20,
	'Дата и время выезда (*)': 20,
	'Категория номера (*)': 25,
	'Тарифный план (*)': 20,
	'Количество взрослых (*)': 12,
	'Количество детей': 12,
	'Стоимость (*)': 15,
	'Валюта (*)': 10,
	Оплачено: 15,
	'Фамилия гостя (*)': 20,
	'Имя гостя': 15,
	'Отчество гостя': 15,
	'Гражданство гостя': 15,
	'Телефон гостя': 18,
	'EMail гостя': 25
}

/**
 * Get number format for a column
 */
function getNumberFormat(columnName: string): string | undefined {
	if (columnName === 'Дата и время заезда (*)' || columnName === 'Дата и время выезда (*)') {
		return 'yyyy-mm-dd hh:mm:ss'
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

	// Style header row
	const headerRow = worksheet.getRow(1)
	headerRow.font = {
		bold: true,
		size: 11,
		name: 'Calibri',
		color: { argb: 'FFFFFFFF' }
	}
	headerRow.fill = {
		type: 'pattern',
		pattern: 'solid',
		fgColor: { argb: 'FF4472C4' } // Blue background
	}
	headerRow.alignment = {
		vertical: 'middle',
		horizontal: 'center',
		wrapText: true
	}
	headerRow.height = 25

	// Apply borders to header row
	headerRow.eachCell({ includeEmpty: true }, cell => {
		cell.border = {
			top: { style: 'thin', color: { argb: 'FF000000' } },
			left: { style: 'thin', color: { argb: 'FF000000' } },
			bottom: { style: 'thin', color: { argb: 'FF000000' } },
			right: { style: 'thin', color: { argb: 'FF000000' } }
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

	// Add data rows
	for (const booking of bookingsArray) {
		const rowData: unknown[] = []
		for (const column of TRAVELLINE_COLUMN_ORDER) {
			const value = booking[column]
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

		// Apply borders to data rows
		row.eachCell({ includeEmpty: true }, cell => {
			cell.border = {
				top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
				left: { style: 'thin', color: { argb: 'FFD9D9D9' } },
				bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
				right: { style: 'thin', color: { argb: 'FFD9D9D9' } }
			}
		})

		// Set row height
		row.height = 18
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
