/**
 * TravelLine booking converter and writer
 *
 * This module provides functionality to convert Edelweiss bookings to TravelLine format
 * and write them to Excel files.
 */

export type { TravelLineBooking, RawTravelLineBooking } from './types.ts'
export type { GenerateTravelLineBookingsOptions } from './converter.ts'
export type { WriteTravelLineBookingsOptions } from './writer.ts'
export type { ParsedRussianName } from './utils.ts'

export { TRAVELLINE_COLUMN_ORDER } from './types.ts'

export {
	convertToTravelLineBooking,
	generateTravelLineBookings,
	toRawTravelLineBooking
} from './converter.ts'

export { writeTravelLineBookings } from './writer.ts'
export { parseRussianName, sanitizeName, formatDateTime } from './utils.ts'
