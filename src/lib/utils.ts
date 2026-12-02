import { clsx, type ClassValue } from 'clsx'
import { twMerge } from 'tailwind-merge'
import type { BudgetAmounts, TripType } from '../types/wizard'

export function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs))
}

export function formatCurrency(amount: number, symbol: string, decimals = 2): string {
  return `${symbol}${amount.toLocaleString(undefined, { minimumFractionDigits: decimals, maximumFractionDigits: decimals })}`
}

export function computeTotalBudget(
  budgets: BudgetAmounts,
  duration: number,
  tripType: TripType = 'flight'
): number {
  const { flights, gas, hotel, food, activities, transport, shopping, misc } = budgets
  // flights and shopping are per-trip totals; the rest are per-day rates.
  // On a road trip, per-day gas/EV takes the place of the one-off airfare.
  const perDay = hotel + food + activities + transport + misc + (tripType === 'road' ? gas : 0)
  return (tripType === 'road' ? 0 : flights) + shopping + perDay * duration
}

/** Non-blank, trimmed road-trip waypoints, in order. */
export function getActiveWaypoints(state: { waypoints: string[] }): string[] {
  return state.waypoints.map(w => w.trim()).filter(Boolean)
}

/** "Denver → Moab → Zion" */
export function getRouteString(state: { waypoints: string[] }): string {
  return getActiveWaypoints(state).join(' → ')
}

/**
 * The display / file name for the trip. Flight: the destination. Road trip: the
 * Trip Name, falling back to the route when it was left blank.
 */
export function getTripName(state: { tripType: TripType; destination: string; waypoints: string[] }): string {
  const name = state.destination.trim()
  if (name || state.tripType !== 'road') return name
  return getRouteString(state)
}
