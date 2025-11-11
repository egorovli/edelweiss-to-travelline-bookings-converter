import type { EdelweissBooking } from '../edelweiss/types.ts'
import type { TravelLineBooking } from './types.ts'

import { formatDateTime, parseRussianName } from './utils.ts'

/**
 * Configuration for generating TravelLine bookings
 */
export interface GenerateTravelLineBookingsOptions {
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
 * Converts an Edelweiss booking to a TravelLine booking
 */
export function convertToTravelLineBooking(
	booking: EdelweissBooking,
	options: GenerateTravelLineBookingsOptions
): TravelLineBooking | undefined {
	// Validate required fields
	if (!booking.bookingId || !booking.checkIn || !booking.checkOut || !booking.adults) {
		return undefined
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
		return undefined
	}

	// Parse payer name
	const nameParts = parseRussianName(booking.payerName)

	// Validate required guest last name
	if (!nameParts.lastName) {
		return undefined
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
export function toRawTravelLineBooking(
	booking: TravelLineBooking
): import('./types.ts').RawTravelLineBooking {
	// If cost is 0 and amountPaid is undefined, treat cost as missing data
	// This prevents writing 0 when there's no actual cost data
	const cost =
		booking.cost === 0 && booking.amountPaid === undefined
			? undefined
			: booking.cost

	// If cost is empty, currency should also be empty
	const currency = cost === undefined ? undefined : booking.currency

	return {
		'Номер бронирования (*)': booking.bookingNumber,
		'Дата и время заезда (*)':
			typeof booking.checkInDateTime === 'string'
				? booking.checkInDateTime
				: booking.checkInDateTime.toISOString().replace('T', ' ').slice(0, 19),
		'Дата и время выезда (*)':
			typeof booking.checkOutDateTime === 'string'
				? booking.checkOutDateTime
				: booking.checkOutDateTime.toISOString().replace('T', ' ').slice(0, 19),
		'Категория номера (*)': booking.roomCategory,
		'Тарифный план (*)': booking.ratePlan,
		'Количество взрослых (*)': booking.adults,
		...(booking.children !== undefined && { 'Количество детей': booking.children }),
		...(cost !== undefined && { 'Стоимость (*)': cost }),
		...(currency !== undefined && { 'Валюта (*)': currency }),
		...(booking.amountPaid !== undefined && { Оплачено: booking.amountPaid }),
		'Фамилия гостя (*)': booking.guestLastName,
		...(booking.guestFirstName !== undefined && { 'Имя гостя': booking.guestFirstName }),
		...(booking.guestMiddleName !== undefined && { 'Отчество гостя': booking.guestMiddleName }),
		...(booking.guestNationality !== undefined && { 'Гражданство гостя': booking.guestNationality }),
		...(booking.guestPhone !== undefined && { 'Телефон гостя': booking.guestPhone }),
		...(booking.guestEmail !== undefined && { 'EMail гостя': booking.guestEmail })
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
): Generator<import('./types.ts').RawTravelLineBooking, void, unknown> {
	for (const booking of bookings) {
		const travelLineBooking = convertToTravelLineBooking(booking, options)
		if (travelLineBooking) {
			yield toRawTravelLineBooking(travelLineBooking)
		}
	}
}
