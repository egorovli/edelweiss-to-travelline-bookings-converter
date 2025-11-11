/**
 * TravelLine booking output format
 *
 * Represents a single row from the TravelLine bookings output Excel file (result.xlsx).
 * All fields correspond to the Russian headers in the Excel file.
 * Fields marked with (*) are required.
 */
export interface TravelLineBooking {
	/**
	 * Booking number (Номер бронирования (*))
	 * Required field
	 * Example: "123456-АБВ"
	 */
	bookingNumber: string

	/**
	 * Check-in date and time (Дата и время заезда (*))
	 * Required field
	 * Format: datetime (e.g., "2018-01-01 12:00:00")
	 */
	checkInDateTime: Date | string

	/**
	 * Check-out date and time (Дата и время выезда (*))
	 * Required field
	 * Format: datetime (e.g., "2018-01-28 00:00:00")
	 */
	checkOutDateTime: Date | string

	/**
	 * Room category (Категория номера (*))
	 * Required field
	 * Example: "ПРИМЕР КАТЕГОРИИ"
	 */
	roomCategory: string

	/**
	 * Rate plan/Tariff (Тарифный план (*))
	 * Required field
	 * Example: "ПРИМЕР ТАРИФА"
	 */
	ratePlan: string

	/**
	 * Number of adults (Количество взрослых (*))
	 * Required field
	 * Example: 2
	 */
	adults: number

	/**
	 * Number of children (Количество детей)
	 * Optional field
	 * Example: 0, 1, 2
	 */
	children?: number

	/**
	 * Total cost/price (Стоимость (*))
	 * Required field
	 * Example: 2500
	 */
	cost: number

	/**
	 * Currency code (Валюта (*))
	 * Required field
	 * ISO 4217 currency code (e.g., "RUB", "USD", "EUR")
	 * Example: "RUB"
	 */
	currency: string

	/**
	 * Amount paid (Оплачено)
	 * Optional field
	 * Example: 1000
	 */
	amountPaid?: number

	/**
	 * Guest last name (Фамилия гостя (*))
	 * Required field
	 * Example: "ИВАНОВ"
	 */
	guestLastName: string

	/**
	 * Guest first name (Имя гостя)
	 * Optional field
	 * Example: "ИВАН"
	 */
	guestFirstName?: string

	/**
	 * Guest patronymic/middle name (Отчество гостя)
	 * Optional field
	 * Example: "ИВАНОВИЧ"
	 */
	guestMiddleName?: string

	/**
	 * Guest nationality/citizenship (Гражданство гостя)
	 * Optional field
	 * Example: "RUS"
	 */
	guestNationality?: string

	/**
	 * Guest phone number (Телефон гостя)
	 * Optional field
	 * Example: "+7 905 333 33 33"
	 */
	guestPhone?: string

	/**
	 * Guest email (EMail гостя)
	 * Optional field
	 * Example: "mail@mail.ru"
	 */
	guestEmail?: string
}

/**
 * Raw TravelLine booking data as extracted from Excel
 * Uses Russian field names matching the Excel headers exactly
 *
 * IMPORTANT: Column order matters for Excel import!
 * The columns must be written in the exact order defined by TRAVELLINE_COLUMN_ORDER
 */
export interface RawTravelLineBooking {
	/** Номер бронирования (*) */
	'Номер бронирования (*)': string | null

	/** Дата и время заезда (*) */
	'Дата и время заезда (*)': Date | string | null

	/** Дата и время выезда (*) */
	'Дата и время выезда (*)': Date | string | null

	/** Категория номера (*) */
	'Категория номера (*)': string | null

	/** Тарифный план (*) */
	'Тарифный план (*)': string | null

	/** Количество взрослых (*) */
	'Количество взрослых (*)': number | null

	/** Количество детей */
	'Количество детей': number | null

	/** Стоимость (*) */
	'Стоимость (*)': number | null

	/** Валюта (*) */
	'Валюта (*)': string | null

	/** Оплачено */
	Оплачено: number | null

	/** Фамилия гостя (*) */
	'Фамилия гостя (*)': string | null

	/** Имя гостя */
	'Имя гостя': string | null

	/** Отчество гостя */
	'Отчество гостя': string | null

	/** Гражданство гостя */
	'Гражданство гостя': string | null

	/** Телефон гостя */
	'Телефон гостя': string | null

	/** EMail гостя */
	'EMail гостя': string | null
}

/**
 * Exact column order for TravelLine Excel export
 * This order MUST be preserved when writing to Excel for import compatibility
 */
export const TRAVELLINE_COLUMN_ORDER: Array<keyof RawTravelLineBooking> = [
	'Номер бронирования (*)',
	'Дата и время заезда (*)',
	'Дата и время выезда (*)',
	'Категория номера (*)',
	'Тарифный план (*)',
	'Количество взрослых (*)',
	'Количество детей',
	'Стоимость (*)',
	'Валюта (*)',
	'Оплачено',
	'Фамилия гостя (*)',
	'Имя гостя',
	'Отчество гостя',
	'Гражданство гостя',
	'Телефон гостя',
	'EMail гостя'
] as const
