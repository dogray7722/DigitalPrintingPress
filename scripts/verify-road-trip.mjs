// Verifies road-trip mode end to end at the workbook level:
//   • one 📍 pin (region banner) per waypoint on ACCOMMODATION, DINING and EXCURSIONS
//   • OVERVIEW's Transportation estimate (H15) = (gas + transport) × days — gas/EV replaces
//     the one-off airfare and folds into the existing row, so no layout moved
//   • the wizard's computeTotalBudget agrees with OVERVIEW's TotalBudget (D16)
//   • flight mode is unchanged: Transportation = flights + transport × days
// Run: node scripts/verify-road-trip.mjs
import { build } from 'esbuild'
import ExcelJS from 'exceljs'
import { rmSync } from 'node:fs'

await build({
  entryPoints: ['src/lib/excel/index.ts', 'src/lib/utils.ts'],
  bundle: true,
  format: 'esm',
  outdir: new URL('./', import.meta.url).pathname + '.roadtrip-out',
  platform: 'node',
  external: ['exceljs', 'jszip', 'date-fns'],
})
const outDir = new URL('./.roadtrip-out/', import.meta.url)
const { generateWorkbook } = await import(new URL('excel/index.js', outDir).href)
const { computeTotalBudget } = await import(new URL('utils.js', outDir).href)
rmSync(new URL(outDir).pathname, { recursive: true, force: true })

let failed = false
function assert(cond, msg) {
  if (!cond) {
    console.error('❌ FAIL:', msg)
    failed = true
    process.exitCode = 1
  } else {
    console.log('✓', msg)
  }
}

const budgets = { flights: 1040, gas: 60, hotel: 195, food: 78, activities: 65, transport: 39, shopping: 200, misc: 52 }
const baseState = {
  tripType: 'road',
  destination: 'Southwest Road Trip',
  waypoints: ['Denver', 'Moab', 'Zion'],
  useRecommendations: true,
  startDate: '2026-07-01',
  duration: 7,
  partyType: 'couple',
  partySize: 2,
  travelMonth: 7,
  overviewImage: null,
  currency: 'USD',
  destinationCurrency: '',
  tripStyle: 'midrange',
  budgets,
  theme: 'sakura',
  accentColor: '',
  fontFamily: 'sans',
  fontSize: 'medium',
  sheets: {
    budgetTracker: true,
    itinerary: true,
    flights: true,
    hotels: true,
    restaurants: true,
    excursions: true,
    packingList: true,
    tasks: true,
    events: false,
  },
}

const region = (name) => ({
  region: name,
  description: `Stop: ${name}`,
  hotels: [{ name: `${name} Lodge`, price: '$150/night', rating: '★★★★' }],
  restaurants: [{ name: `${name} Diner`, cuisine: 'American', price: '$$' }],
  excursions: [{ name: `${name} Hike`, duration: '3 hrs', price: 'Free' }],
})
const recommendations = {
  regions: baseState.waypoints.map(region),
  itinerary: [{ day: 1, location: 'Denver', morning: 'Depart' }],
  events: [],
}

async function load(state, recs) {
  const blob = await generateWorkbook(state, recs)
  const buf = Buffer.from(await blob.arrayBuffer())
  const wb = new ExcelJS.Workbook()
  await wb.xlsx.load(buf)
  return wb
}

function cellText(cell) {
  const v = cell.value
  if (v == null) return ''
  if (typeof v === 'object') return String(v.result ?? v.text ?? (v.richText ? v.richText.map((r) => r.text).join('') : ''))
  return String(v)
}

// --- Road trip ---------------------------------------------------------------------
const road = await load(baseState, recommendations)
for (const sheet of ['ACCOMMODATION', 'DINING', 'EXCURSIONS']) {
  const ws = road.getWorksheet(sheet)
  const pins = []
  ws.eachRow((row) => {
    const t = cellText(row.getCell(1))
    if (t.startsWith('📍')) pins.push(t)
  })
  assert(pins.length === 3, `${sheet}: one 📍 pin per waypoint (found ${pins.length})`)
  for (const wp of baseState.waypoints) {
    assert(pins.some((p) => p.includes(wp)), `${sheet}: pin for ${wp}`)
  }
}

const overview = road.getWorksheet('OVERVIEW')
const expectedTransport = (budgets.gas + budgets.transport) * baseState.duration
assert(
  Number(cellText(overview.getCell('H15'))) === expectedTransport,
  `road: Transportation H15 = (gas + transport) × days = ${expectedTransport}`
)
const expectedTotal = computeTotalBudget(budgets, baseState.duration, 'road')
assert(
  Number(cellText(overview.getCell('D16'))) === expectedTotal,
  `road: OVERVIEW TotalBudget D16 matches computeTotalBudget (${expectedTotal})`
)
assert(
  expectedTotal === computeTotalBudget({ ...budgets, flights: 99999 }, baseState.duration, 'road'),
  'road: airfare is ignored in the total'
)

// --- Flight mode unchanged ------------------------------------------------------------
const flight = await load({ ...baseState, tripType: 'flight', waypoints: [], destination: 'Lisbon' }, undefined)
const fOverview = flight.getWorksheet('OVERVIEW')
const expectedFlight = budgets.flights + budgets.transport * baseState.duration
assert(
  Number(cellText(fOverview.getCell('H15'))) === expectedFlight,
  `flight: Transportation H15 = flights + transport × days = ${expectedFlight}`
)
assert(
  Number(cellText(fOverview.getCell('D16'))) === computeTotalBudget(budgets, baseState.duration, 'flight'),
  'flight: OVERVIEW TotalBudget D16 matches computeTotalBudget'
)

if (!failed) console.log('\nAll road-trip checks passed.')
