/**
 * Parses a date string in DD.MM.YY format to a Temporal.PlainDate object
 * @param dateStr Date string in format DD.MM.YY (e.g., "05.11.25")
 * @returns Temporal.PlainDate object or undefined if parsing fails
 */
export function parseDate(dateStr: string | null | undefined): Temporal.PlainDate | undefined {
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
export function calculateNights(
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
