/**
 * Gender values (Пол)
 */
export enum Gender {
	Male = 'М',
	Female = 'Ж'
}

/**
 * Edelweiss booking entry from Excel file
 *
 * Represents a single row from the Edelweiss bookings spreadsheet.
 * All fields correspond to the Russian headers in the Excel file.
 */
export interface EdelweissBooking {
	/**
	 * Sequential row number (№)
	 * Example: 1, 2, 3, 4, 5
	 */
	rowNumber?: number

	/**
	 * Booking ID (Бронь)
	 * Example: 112505, 112542, 111686
	 */
	bookingId?: number

	/**
	 * Creation date (Создано)
	 * Format: DD.MM.YY (e.g., "05.11.25" for November 5, 2025)
	 * Note: Year is 2-digit, assumes 20XX for years 00-99
	 */
	createdDate?: string

	/**
	 * Room/Unit number (Номер)
	 * Stored as string to preserve leading zeros and formatting
	 * Example: "101", "102", "201"
	 */
	roomNumber?: string

	/**
	 * Payer name (Плательщик)
	 * Full name of the person responsible for payment
	 * May contain asterisks or extra spaces
	 * Example: "Гусак Лариса Петровна", "Иванова Марина Александровна"
	 */
	payerName?: string

	/**
	 * Organization name (Организация)
	 * Company or organization name
	 * Example: "Travelline"
	 */
	organization?: string

	/**
	 * Gender (Пол)
	 * М = Male, Ж = Female
	 * May be empty/undefined in some rows
	 */
	gender?: Gender

	/**
	 * Number of adults (ВЗР - Взрослые)
	 * Example: 1, 2
	 */
	adults?: number

	/**
	 * Check-in date (Заезд)
	 * Format: DD.MM.YY (e.g., "30.11.25" for November 30, 2025)
	 */
	checkIn?: string

	/**
	 * Check-out date (Выезд)
	 * Format: DD.MM.YY (e.g., "01.12.25" for December 1, 2025)
	 */
	checkOut?: string

	/**
	 * Number of nights (Сут.)
	 * Should match the difference between check-in and check-out dates
	 * Example: 1, 2, 3, 4
	 */
	nights?: number

	/**
	 * Tariff name
	 * Example: "--RR--", "Апартаменты 2024"
	 * Located in column P (index 15)
	 */
	tariff?: string

	/**
	 * Amount paid
	 * Total payment amount
	 * Example: 5530, 9310, 16590, 18620
	 * Located in column Q (index 16)
	 */
	amountPaid?: number

	/**
	 * Currency code
	 * ISO 4217 currency code (e.g., "RUB", "USD", "EUR")
	 * Defaults to "RUB" for Russian Rubles
	 */
	currency: string
}

/**
 * Raw booking data as extracted from Excel
 * Uses Russian field names matching the Excel headers exactly
 */
export interface RawEdelweissBooking {
	/** № */
	'№': number | string | null

	/** Бронь */
	'Бронь': number | string | null

	/** Создано */
	'Создано': string | null

	/** Номер */
	'Номер': string | null

	/** Плательщик */
	'Плательщик': string | null

	/** Организация */
	'Организация': string | null

	/** Пол (column G, index 6) */
	'Пол': string | null

	/** ВЗР - Взрослые (column H, index 7) */
	'ВЗР': number | string | null

	/** Заезд (column L, index 11) */
	'Заезд': string | null

	/** Выезд (column M, index 12) */
	'Выезд': string | null

	/** Сут. (column N, index 13) */
	'Сут.': number | string | null

	/** Tariff (column P, index 15, no header) */
	tariff: string | null

	/** Amount paid (column Q, index 16, no header) */
	amountPaid: number | string | null
}

/**
 * Expected headers in order for Edelweiss Excel files
 */
export const EXPECTED_HEADERS = [
	'№',
	'Бронь',
	'Создано',
	'Номер',
	'Плательщик',
	'Организация'
] as const

/**
 * Worksheet location information
 */
export interface WorksheetLocation {
	worksheetName: string
	startRow: number
	startColumn: number
}
