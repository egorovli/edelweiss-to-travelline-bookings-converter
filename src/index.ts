import 'temporal-polyfill/global'

import type {
	EdelweissBooking,
	RawEdelweissBooking,
	RawTravelLineBooking,
	TravelLineBooking
} from './types.ts'
import { TRAVELLINE_COLUMN_ORDER } from './types.ts'

import * as fs from 'node:fs'
import { Readable } from 'node:stream'

import { Command } from 'commander'
import * as XLSX from 'xlsx'

import { Gender } from './types.ts'

XLSX.set_fs(fs)
XLSX.stream.set_readable(Readable)

interface Options {
	input?: string
	output?: string
}

interface WorksheetLocation {
	worksheetName: string
	startRow: number
	startColumn: number
}

// Expected headers in order
const EXPECTED_HEADERS = ['№', 'Бронь', 'Создано', 'Номер', 'Плательщик', 'Организация'] as const

/**
 * Parses a date string in DD.MM.YY format to a Temporal.PlainDate object
 * @param dateStr Date string in format DD.MM.YY (e.g., "05.11.25")
 * @returns Temporal.PlainDate object or undefined if parsing fails
 */
function parseDate(dateStr: string | null | undefined): Temporal.PlainDate | undefined {
	if (!dateStr || typeof dateStr !== 'string') {
		return undefined
	}

	const trimmed = dateStr.trim()
	const match = trimmed.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2,4})$/)

	if (!match) {
		return undefined
	}

	const day = Number.parseInt(match[1] ?? '0', 10)
	const month = Number.parseInt(match[2] ?? '0', 10)
	const yearStr = match[3] ?? '00'

	// Handle 2-digit year (assume 20XX for years 00-99)
	const year =
		yearStr.length === 2 ? 2000 + Number.parseInt(yearStr, 10) : Number.parseInt(yearStr, 10)

	// Validate basic ranges
	if (day < 1 || day > 31 || month < 1 || month > 12 || year < 1900 || year > 2100) {
		return undefined
	}

	try {
		// Temporal.PlainDate.from will validate the date (e.g., invalid dates like Feb 30)
		return Temporal.PlainDate.from({ year, month, day })
	} catch {
		return undefined
	}
}

/**
 * Calculates the number of nights between check-in and check-out dates
 * Returns undefined if dates cannot be parsed
 */
function calculateNights(
	checkIn: string | undefined,
	checkOut: string | undefined
): number | undefined {
	if (!checkIn || !checkOut) {
		return undefined
	}

	const checkInDate = parseDate(checkIn)
	const checkOutDate = parseDate(checkOut)

	if (!checkInDate || !checkOutDate) {
		return undefined
	}

	// Use Temporal date arithmetic to calculate the difference
	const difference = checkOutDate.since(checkInDate, { largestUnit: 'day' })

	// If check-out is before or equal to check-in, return undefined
	if (difference.sign <= 0) {
		return undefined
	}

	return Number(difference.days)
}

/**
 * Converts a raw Excel row to a typed EdelweissBooking object
 */
function parseBookingRow(raw: RawEdelweissBooking): EdelweissBooking {
	const result: EdelweissBooking = {
		currency: 'RUB'
	}

	// Parse row number (№)
	if (raw['№'] !== null && raw['№'] !== undefined && raw['№'] !== '') {
		const num = typeof raw['№'] === 'number' ? raw['№'] : Number.parseInt(String(raw['№']), 10)
		if (!Number.isNaN(num)) {
			result.rowNumber = num
		}
	}

	// Parse booking ID (Бронь)
	if (raw['Бронь'] !== null && raw['Бронь'] !== undefined && raw['Бронь'] !== '') {
		const num =
			typeof raw['Бронь'] === 'number' ? raw['Бронь'] : Number.parseInt(String(raw['Бронь']), 10)
		if (!Number.isNaN(num)) {
			result.bookingId = num
		}
	}

	// Parse created date (Создано)
	const createdDateStr = raw['Создано']?.trim()
	if (createdDateStr) {
		result.createdDate = createdDateStr
	}

	// Parse room number (Номер) - keep as string to preserve formatting
	const roomNumberStr = raw['Номер']?.trim()
	if (roomNumberStr) {
		result.roomNumber = roomNumberStr
	}

	// Parse payer name (Плательщик) - trim whitespace
	const payerNameStr = raw['Плательщик']?.trim()
	if (payerNameStr) {
		result.payerName = payerNameStr
	}

	// Parse organization (Организация) - trim whitespace
	const organizationStr = raw['Организация']?.trim()
	if (organizationStr) {
		result.organization = organizationStr
	}

	// Parse gender (Пол) - М or Ж
	const genderStr = raw['Пол']?.trim()
	if (genderStr === Gender.Male) {
		result.gender = Gender.Male
	} else if (genderStr === Gender.Female) {
		result.gender = Gender.Female
	}

	// Parse adults (ВЗР)
	if (raw['ВЗР'] !== null && raw['ВЗР'] !== undefined && raw['ВЗР'] !== '') {
		const num =
			typeof raw['ВЗР'] === 'number' ? raw['ВЗР'] : Number.parseInt(String(raw['ВЗР']), 10)
		if (!Number.isNaN(num) && num > 0) {
			result.adults = num
		}
	}

	// Parse check-in date (Заезд)
	const checkInStr = raw['Заезд']?.trim()
	if (checkInStr) {
		result.checkIn = checkInStr
	}

	// Parse check-out date (Выезд)
	const checkOutStr = raw['Выезд']?.trim()
	if (checkOutStr) {
		result.checkOut = checkOutStr
	}

	// Parse nights (Сут.)
	if (raw['Сут.'] !== null && raw['Сут.'] !== undefined && raw['Сут.'] !== '') {
		const num =
			typeof raw['Сут.'] === 'number' ? raw['Сут.'] : Number.parseInt(String(raw['Сут.']), 10)
		if (!Number.isNaN(num) && num >= 0) {
			result.nights = num
		}
	}

	// Validate nights against check-in/check-out dates
	if (result.nights !== undefined && result.checkIn && result.checkOut) {
		const calculatedNights = calculateNights(result.checkIn, result.checkOut)
		if (calculatedNights !== undefined && calculatedNights !== result.nights) {
			// Log warning but don't fail - data might be correct, just different calculation
			// In production, you might want to log this as a data quality issue
		}
	}

	// Parse tariff (column P, index 15)
	const tariffStr = raw.tariff?.trim()
	if (tariffStr) {
		result.tariff = tariffStr
	}

	// Parse amount paid (column Q, index 16)
	if (raw.amountPaid !== null && raw.amountPaid !== undefined && raw.amountPaid !== '') {
		const num =
			typeof raw.amountPaid === 'number'
				? raw.amountPaid
				: Number.parseFloat(
						String(raw.amountPaid)
							.replace(/[^\d.,-]/g, '')
							.replace(',', '.')
					)
		if (!Number.isNaN(num) && num >= 0) {
			result.amountPaid = Math.round(num)
		}
	}

	return result
}

/**
 * Configuration for generating TravelLine bookings
 */
interface GenerateTravelLineBookingsOptions {
	/**
	 * Function to map room number to category name
	 * @param roomNumber Room number from Edelweiss booking
	 * @param booking Full Edelweiss booking object for context
	 * @returns Category name for the room
	 */
	roomCategoryMapper: (roomNumber: string | undefined, booking: EdelweissBooking) => string

	/**
	 * Function to determine check-in time based on booking data
	 * @param booking Edelweiss booking object
	 * @returns Time string in HH:mm format (e.g., "12:00")
	 * @default "12:00"
	 */
	getCheckInTime?: (booking: EdelweissBooking) => string

	/**
	 * Function to determine check-out time based on booking data
	 * @param booking Edelweiss booking object
	 * @returns Time string in HH:mm format (e.g., "12:00")
	 * @default "12:00"
	 */
	getCheckOutTime?: (booking: EdelweissBooking) => string

	/**
	 * Default currency if not specified in booking
	 * @default "RUB"
	 */
	defaultCurrency?: string
}

/**
 * Sanitizes a name by removing special characters (including asterisks) and trimming whitespace
 * @param name The name to sanitize
 * @returns The cleaned name string
 */
function sanitizeName(name: string | undefined): string {
	if (!name) {
		return ''
	}

	// Trim and remove special characters (asterisks, etc.)
	return name.trim().replace(/[*\u002A\u2217\uFF0A]/g, '').trim()
}

/**
 * Parsed Russian name components
 */
interface ParsedRussianName {
	lastName: string
	firstName?: string
	middleName?: string
}

/**
 * Parses a Russian name into last name, first name, and patronymic
 * Assumes format: "Last First Patronymic" or "Last First" or "Last"
 * Removes special characters (including asterisks) before parsing
 */
function parseRussianName(name: string | undefined): ParsedRussianName {
	if (!name) {
		return { lastName: '' }
	}

	const cleanedName = sanitizeName(name)
	const parts = cleanedName.split(/\s+/).filter((p) => p.length > 0)

	if (parts.length === 0) {
		return { lastName: '' }
	}

	if (parts.length === 1) {
		return { lastName: parts[0] ?? '' }
	}

	if (parts.length === 2) {
		return {
			lastName: parts[0] ?? '',
			firstName: parts[1]
		}
	}

	// 3 or more parts: Last First Middle
	return {
		lastName: parts[0] ?? '',
		firstName: parts[1],
		middleName: parts.slice(2).join(' ')
	}
}

/**
 * Converts a date string (DD.MM.YY) to a datetime string (YYYY-MM-DD HH:mm:ss)
 */
function formatDateTime(dateStr: string | undefined, timeStr: string): string | undefined {
	if (!dateStr) {
		return undefined
	}

	const date = parseDate(dateStr)
	if (!date) {
		return undefined
	}

	// Format as YYYY-MM-DD HH:mm:ss
	const year = date.year.toString().padStart(4, '0')
	const month = date.month.toString().padStart(2, '0')
	const day = date.day.toString().padStart(2, '0')

	return `${year}-${month}-${day} ${timeStr}:00`
}

/**
 * Converts an Edelweiss booking to a TravelLine booking
 */
function convertToTravelLineBooking(
	booking: EdelweissBooking,
	options: GenerateTravelLineBookingsOptions
): TravelLineBooking | null {
	// Validate required fields
	if (!booking.bookingId || !booking.checkIn || !booking.checkOut || !booking.adults) {
		return null
	}

	// Get room category
	const roomCategory = options.roomCategoryMapper(booking.roomNumber, booking)

	// Get check-in/check-out times
	const checkInTime = options.getCheckInTime?.(booking) ?? '12:00'
	const checkOutTime = options.getCheckOutTime?.(booking) ?? '12:00'

	// Format dates with times
	const checkInDateTime = formatDateTime(booking.checkIn, checkInTime)
	const checkOutDateTime = formatDateTime(booking.checkOut, checkOutTime)

	if (!checkInDateTime || !checkOutDateTime) {
		return null
	}

	// Parse payer name
	const nameParts = parseRussianName(booking.payerName)

	// Validate required guest last name
	if (!nameParts.lastName) {
		return null
	}

	// Build TravelLine booking
	const travelLineBooking: TravelLineBooking = {
		bookingNumber: booking.bookingId.toString(),
		checkInDateTime,
		checkOutDateTime,
		roomCategory,
		ratePlan: booking.tariff ?? '',
		adults: booking.adults,
		// Children field is optional - leave undefined if not provided
		cost: booking.amountPaid ?? 0,
		currency: booking.currency ?? options.defaultCurrency ?? 'RUB',
		amountPaid: booking.amountPaid,
		guestLastName: nameParts.lastName,
		guestFirstName: nameParts.firstName,
		guestMiddleName: nameParts.middleName
	}

	return travelLineBooking
}

/**
 * Converts a TravelLine booking to raw format for Excel export
 */
function toRawTravelLineBooking(booking: TravelLineBooking): RawTravelLineBooking {
	return {
		'Номер бронирования (*)': booking.bookingNumber,
		'Дата и время заезда (*)': typeof booking.checkInDateTime === 'string' 
			? booking.checkInDateTime 
			: booking.checkInDateTime.toISOString().replace('T', ' ').slice(0, 19),
		'Дата и время выезда (*)': typeof booking.checkOutDateTime === 'string'
			? booking.checkOutDateTime
			: booking.checkOutDateTime.toISOString().replace('T', ' ').slice(0, 19),
		'Категория номера (*)': booking.roomCategory,
		'Тарифный план (*)': booking.ratePlan,
		'Количество взрослых (*)': booking.adults,
		'Количество детей': booking.children ?? null,
		'Стоимость (*)': booking.cost,
		'Валюта (*)': booking.currency,
		Оплачено: booking.amountPaid ?? null,
		'Фамилия гостя (*)': booking.guestLastName,
		'Имя гостя': booking.guestFirstName ?? null,
		'Отчество гостя': booking.guestMiddleName ?? null,
		'Гражданство гостя': booking.guestNationality ?? null,
		'Телефон гостя': booking.guestPhone ?? null,
		'EMail гостя': booking.guestEmail ?? null
	}
}

/**
 * Generates TravelLine booking data from Edelweiss bookings
 * Uses generator pattern for memory-efficient processing
 *
 * @param bookings Iterable of Edelweiss bookings
 * @param options Configuration options
 * @yields RawTravelLineBooking objects ready for Excel export
 */
export function* generateTravelLineBookings(
	bookings: Iterable<EdelweissBooking>,
	options: GenerateTravelLineBookingsOptions
): Generator<RawTravelLineBooking, void, unknown> {
	for (const booking of bookings) {
		const travelLineBooking = convertToTravelLineBooking(booking, options)
		if (travelLineBooking) {
			yield toRawTravelLineBooking(travelLineBooking)
		}
	}
}

/**
 * Options for writing TravelLine bookings to Excel
 */
interface WriteTravelLineBookingsOptions {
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
function findWorksheetWithHeaders(workbook: XLSX.WorkBook): WorksheetLocation | undefined {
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

export const convert = new Command('convert')
	.description('Convert')
	.optionsGroup('Input options')
	.option('-i, --input [input]', 'Path to the input file')
	.optionsGroup('Output options')
	.option('-o, --output [output]', 'Path to the output file')

convert.action(async function convert(options: Options): Promise<void> {
	let input: Buffer

	if (options?.input) {
		// Read from filepath
		const file = Bun.file(options.input)
		const exists = await file.exists()
		if (!exists) {
			console.error(`Error: File not found: ${options.input}`)
			process.exit(1)
		}
		input = Buffer.from(await file.arrayBuffer())
	} else {
		// Read from stdin
		if (process.stdin.isTTY) {
			console.error('Error: No filepath specified and no input from stdin')
			process.exit(1)
		}

		const chunks: Buffer[] = []
		for await (const chunk of process.stdin) {
			chunks.push(chunk)
		}
		input = Buffer.concat(chunks)

		if (input.length === 0) {
			console.error('Error: No input provided from stdin')
			process.exit(1)
		}
	}

	const isStdout = !options?.output

	// Log to stderr to avoid interfering with stdout when piping
	if (!isStdout) {
		console.log('Convert command executed', options.input || 'stdin')
		console.log('Input size:', input.length, 'bytes')
	}

	const workbook = XLSX.read(input, { type: 'buffer' })

	// Find the relevant worksheet and starting position
	const location = findWorksheetWithHeaders(workbook)

	if (!location) {
		console.error(
			'Error: Could not find worksheet with expected headers:',
			EXPECTED_HEADERS.join(', ')
		)
		process.exit(1)
	}

	if (!isStdout) {
		console.log('Found worksheet:', location.worksheetName)
		console.log('Starting row:', location.startRow + 1) // Convert to 1-based for display
		console.log('Starting column:', location.startColumn + 1) // Convert to 1-based for display
		console.log(
			'Headers found at:',
			XLSX.utils.encode_cell({ r: location.startRow, c: location.startColumn })
		)
	}

	// Extract data rows
	const worksheet = workbook.Sheets[location.worksheetName]
	if (!worksheet) {
		console.error(`Error: Worksheet "${location.worksheetName}" not found`)
		process.exit(1)
	}

	const data = XLSX.utils.sheet_to_json<string[]>(worksheet, {
		header: 1,
		defval: ''
	}) as string[][]

	const headerRow = data[location.startRow]
	if (!headerRow) {
		console.error('Error: Header row not found')
		process.exit(1)
	}

	const headers = EXPECTED_HEADERS.map((_, i) => headerRow[location.startColumn + i])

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
			'№': row[baseCol + 0] || null,
			'Бронь': row[baseCol + 1] || null,
			'Создано': row[baseCol + 2] || null,
			'Номер': row[baseCol + 3] || null,
			'Плательщик': row[baseCol + 4] || null,
			'Организация': row[baseCol + 5] || null,
			'Пол': genderCol !== undefined ? row[genderCol] || null : null,
			'ВЗР': adultsCol !== undefined ? row[adultsCol] || null : null,
			'Заезд': checkInCol !== undefined ? row[checkInCol] || null : null,
			'Выезд': checkOutCol !== undefined ? row[checkOutCol] || null : null,
			'Сут.': nightsCol !== undefined ? row[nightsCol] || null : null,
			tariff: tariffCol !== undefined ? row[tariffCol] || null : null,
			amountPaid: amountCol !== undefined ? row[amountCol] || null : null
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

	if (!isStdout) {
		console.log(`\nParsed ${bookings.length} booking entries`)
	}

	if (bookings.length === 0) {
		console.error('Error: No valid bookings found to convert')
		process.exit(1)
	}

	// Default room category mapper - uses room number as category
	// This can be customized via options in the future
	const roomCategoryMapper = (roomNumber: string | undefined): string => {
		if (!roomNumber) {
			return 'Не указано'
		}
		return roomNumber.trim() || 'Не указано'
	}

	// Generate TravelLine bookings
	const travelLineBookings = generateTravelLineBookings(bookings, {
		roomCategoryMapper,
		getCheckInTime: () => '12:00', // Default check-in time
		getCheckOutTime: () => '12:00', // Default check-out time
		defaultCurrency: 'RUB'
	})

	// Write to output file or stdout
	try {
		await writeTravelLineBookings(travelLineBookings, {
			outputPath: options?.output,
			sheetName: 'Лист1'
		})

		if (options?.output) {
			console.log(`\nSuccessfully wrote ${bookings.length} bookings to: ${options.output}`)
		}
		// When writing to stdout, don't log anything to avoid interfering with binary data
	} catch (error) {
		console.error('Error writing TravelLine bookings:', error instanceof Error ? error.message : String(error))
		process.exit(1)
	}
})

export const program = new Command('converter')
	.version(Bun.env.VERSION ?? '0.0.0', '--version')
	.addCommand(convert, { isDefault: true })
	.helpCommand(false)

program.parse(process.argv)
