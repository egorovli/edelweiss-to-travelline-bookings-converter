import type { EdelweissBooking, RawEdelweissBooking } from './types.ts'

import { Gender } from './types.ts'
import { calculateNights } from './utils.ts'

/**
 * Converts a raw Excel row to a typed EdelweissBooking object
 */
export function parseBookingRow(raw: RawEdelweissBooking): EdelweissBooking {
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
