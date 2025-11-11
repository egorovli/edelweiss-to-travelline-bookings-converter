import 'temporal-polyfill/global'

import type { EdelweissBooking } from './lib/edelweiss/index.ts'

import * as fs from 'node:fs'
import { Readable } from 'node:stream'

import { Command } from 'commander'
import * as XLSX from 'xlsx'

import * as edelweiss from './lib/edelweiss/index.ts'
import * as travelline from './lib/travelline/index.ts'

XLSX.set_fs(fs)
XLSX.stream.set_readable(Readable)

interface Options {
	input?: string
	output?: string
}

export const convert = new Command('convert')
	.description('Convert Edelweiss bookings to TravelLine format')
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
	const location = edelweiss.findWorksheetWithHeaders(workbook)

	if (!location) {
		console.error(
			'Error: Could not find worksheet with expected headers:',
			edelweiss.EXPECTED_HEADERS.join(', ')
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

	// Read Edelweiss bookings from the workbook
	let bookings: EdelweissBooking[]
	try {
		bookings = edelweiss.readEdelweissBookings({
			workbook,
			location
		})
	} catch (error) {
		console.error(
			'Error reading Edelweiss bookings:',
			error instanceof Error ? error.message : String(error)
		)
		process.exit(1)
	}

	if (!isStdout) {
		console.log(`\nParsed ${bookings.length} booking entries`)
	}

	bookings = bookings.filter(
		booking => !booking.organization || ['-', 'НЕТ'].includes(booking.organization)
	)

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

		const key = roomNumber.trim()
		const map: Record<string, string> = {
			'102': 'Стандарт'
		}

		return map[key] || key
	}

	// Generate TravelLine bookings
	const travelLineBookings = travelline.generateTravelLineBookings(bookings, {
		roomCategoryMapper,

		getCheckInTime(booking) {
			return booking.tariff?.toLowerCase().includes('апартамент') ? '15:00' : '14:00'
		},

		getCheckOutTime(booking) {
			return '12:00'
		},

		defaultCurrency: 'RUB'
	})

	// Write to output file or stdout
	try {
		await travelline.writeTravelLineBookings(travelLineBookings, {
			outputPath: options?.output,
			sheetName: 'Лист1'
		})

		if (options?.output) {
			console.log(`\nSuccessfully wrote ${bookings.length} bookings to: ${options.output}`)
		}
		// When writing to stdout, don't log anything to avoid interfering with binary data
	} catch (error) {
		console.error(
			'Error writing TravelLine bookings:',
			error instanceof Error ? error.message : String(error)
		)
		process.exit(1)
	}
})

export const program = new Command('converter')
	.version(Bun.env.VERSION ?? '0.0.0', '--version')
	.addCommand(convert, { isDefault: true })
	.helpCommand(false)

program.parse(process.argv)
