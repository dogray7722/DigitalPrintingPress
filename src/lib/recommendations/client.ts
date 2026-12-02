import type { Recommendations, RecommendationRequest, RegionRec, PlaceRec, ExchangeRate } from './types'

function normalizePlaces(raw: unknown): PlaceRec[] {
  if (!Array.isArray(raw)) return []
  return raw
    .filter((p): p is PlaceRec => !!p && typeof (p as PlaceRec).name === 'string')
    .map((p) => ({
      name: p.name,
      price: p.price,
      rating: p.rating,
      cuisine: p.cuisine,
      duration: p.duration,
      description: p.description,
    }))
}

function normalizeRegions(raw: unknown): RegionRec[] {
  if (!Array.isArray(raw)) return []
  return raw
    .filter((r): r is RegionRec => !!r && typeof (r as RegionRec).region === 'string')
    .map((r) => ({
      region: r.region,
      description: r.description,
      hotels: normalizePlaces(r.hotels),
      restaurants: normalizePlaces(r.restaurants),
      excursions: normalizePlaces(r.excursions),
    }))
}

export async function fetchExchangeRate(from: string, to: string): Promise<ExchangeRate | null> {
  try {
    const resp = await fetch('/api/exchange-rate', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ from, to }),
    })
    if (!resp.ok) return null
    return (await resp.json()) as ExchangeRate
  } catch {
    return null
  }
}

/**
 * Road-trip research: one 'places' request per waypoint (each becomes its own pin in the
 * HOTELS / RESTAURANTS / EXCURSIONS guides) plus one 'route' request for the itinerary and
 * events. A waypoint that fails is skipped so the rest still render; if every request fails
 * the first error is rethrown.
 */
export async function fetchRoadTripRecommendations(
  waypoints: string[],
  base: Pick<RecommendationRequest, 'duration' | 'partySize' | 'travelMonth' | 'tripStyle'>
): Promise<Recommendations> {
  const [routeResult, ...placeResults] = await Promise.allSettled([
    fetchRecommendations({ ...base, scope: 'route', destination: waypoints.join(' → '), waypoints }),
    ...waypoints.map((wp) => fetchRecommendations({ ...base, scope: 'places', destination: wp })),
  ])

  const regions: RegionRec[] = []
  placeResults.forEach((r, i) => {
    if (r.status !== 'fulfilled') return
    const first = r.value.regions[0]
    if (!first) return
    // Force the banner to the waypoint's own name so each stop reads as its own pin.
    regions.push({ ...first, region: waypoints[i] })
  })

  const route = routeResult.status === 'fulfilled' ? routeResult.value : undefined

  if (!route && regions.length === 0) {
    const firstError = [routeResult, ...placeResults].find(
      (r): r is PromiseRejectedResult => r.status === 'rejected'
    )
    throw firstError?.reason instanceof Error ? firstError.reason : new Error('Recommendations request failed')
  }

  return { regions, itinerary: route?.itinerary ?? [], events: route?.events ?? [] }
}

export async function fetchRecommendations(
  input: RecommendationRequest
): Promise<Recommendations> {
  const resp = await fetch('/api/recommendations', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(input),
  })

  if (!resp.ok) {
    const data = await resp.json().catch(() => ({ error: resp.statusText }))
    throw new Error(data.error || `Request failed (${resp.status})`)
  }

  const data = (await resp.json()) as Partial<Recommendations>

  return {
    regions: normalizeRegions(data.regions),
    itinerary: Array.isArray(data.itinerary) ? data.itinerary : [],
    events: Array.isArray(data.events) ? data.events : [],
  }
}
