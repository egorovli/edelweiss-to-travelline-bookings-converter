import { parseDate } from '../edelweiss/utils.ts'

/**
 * Sanitizes a name by removing special characters (including asterisks) and trimming whitespace
 * @param name The name to sanitize
 * @returns The cleaned name string
 */
export function sanitizeName(name: string | undefined): string {
	if (!name) {
		return ''
	}

	// Trim and remove special characters (asterisks, etc.)
	return name
		.trim()
		.replace(/[*\u002A\u2217\uFF0A]/g, '')
		.replace(/[-]/g, '')
}

/**
 * Sanitizes a tariff name by stripping leading and trailing spaces, dashes, and special characters
 * @param tariff The tariff name to sanitize
 * @returns The cleaned tariff string
 */
export function sanitizeTariff(tariff: string | undefined): string {
	if (!tariff) {
		return ''
	}

	return tariff
		.trim()
		.replace(/[*\u002A\u2217\uFF0A]/g, '')
		.replace(/[--]/g, '')
}

/**
 * Parsed Russian name components
 */
export interface ParsedRussianName {
	lastName: string
	firstName?: string
	middleName?: string
}

/**
 * Parses a Russian name into last name, first name, and patronymic
 * Assumes format: "Last First Patronymic" or "Last First" or "Last"
 * Removes special characters (including asterisks) before parsing
 */
export function parseRussianName(name: string | undefined): ParsedRussianName {
	if (!name) {
		return { lastName: '' }
	}

	const cleanedName = sanitizeName(name)
	const parts = cleanedName.split(/\s+/).filter(p => p.length > 0)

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
export function formatDateTime(dateStr: string | undefined, timeStr: string): string | undefined {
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
