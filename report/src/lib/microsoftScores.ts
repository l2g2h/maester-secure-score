// The scores Microsoft computes for the tenant, read from MicrosoftScores in the result. A run holds them
// only when it was asked to (GlobalSettings.MicrosoftScores), so most results have none and the report then
// shows nothing about them.
//
// Three sources: Microsoft Secure Score, the Azure secure score of Defender for Cloud, and the Defender for
// Endpoint exposure score and device score. A run asks for each one separately. The Azure and Defender for
// Endpoint scores get a card only when the run asked for them; a score that was asked for and could not be read
// keeps its card, with the reason. Nothing ever shows a zero for a score that was not read.

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Raw = Record<string, any>

export interface ScoreCategory {
  name: string
  score: number
  max: number | null
  percent: number | null
  /** The average of similar-size organizations for this category, as a percentage. */
  peer: number | null
}

export interface ScoreAction {
  id: string
  /** The row Maester wrote for this action, when the run included that check. */
  rowId: string
  title: string
  product: string
  status: "Completed" | "Partial" | "ToAddress"
  score: number
  max: number | null
  /** The points still to gain. */
  gap: number
  /** The gap as a share of the tenant's maximum score, in percent. */
  gain: number
  userImpact: string
}

export interface TrendPoint { date: string; percent: number }

export interface SecureScore {
  status: string
  reason: string
  asOf: string
  score: number
  max: number
  percent: number
  similar: { percent: number; from: number | null; to: number | null } | null
  /** The day the comparison figures are from, when that is not the day of the score. */
  comparedAsOf: string
  allTenants: number | null
  categories: ScoreCategory[]
  trend: TrendPoint[]
  /** The change in percentage points against the day nearest to that many days back, when the run holds it. */
  change30: number | null
  change90: number | null
  actions: ScoreAction[]
  open: ScoreAction[]
  /** The points all open actions are worth together. */
  gap: number
  unscored: number
}

export interface AzureSubscriptionScore { id: string; name: string; score: number; max: number; percent: number | null }

export interface AzureScore {
  status: string
  reason: string
  /** The combined score of all subscriptions, weighted as Defender for Cloud weights them. */
  percent: number | null
  subscriptions: AzureSubscriptionScore[]
}

export interface DeviceScores {
  status: string
  reason: string
  /** Exposure score, 0 to 100; lower is better. */
  exposure: number | null
  level: string
  exposureAsOf: string
  /** Microsoft Secure Score for Devices, in points; higher is better. */
  devices: number | null
  devicesAsOf: string
}

export interface MicrosoftScores {
  secureScore: SecureScore | null
  azure: AzureScore | null
  devices: DeviceScores | null
  /** Sources this run did not ask for that still get a card: only Secure Score, the page's main figure. */
  placeholders: { key: string; name: string; note: string }[]
}

const SERVICE_NAME: Record<string, string> = {
  AzureAD: "Microsoft Entra ID", AAD: "Microsoft Entra ID", MDO: "Defender for Office 365", EXO: "Exchange Online", "MS Teams": "Microsoft Teams",
  MIP: "Microsoft Purview", SPO: "SharePoint and OneDrive", OD4B: "SharePoint and OneDrive", MDATP: "Defender for Endpoint", "Azure ATP": "Defender for Identity",
  MCAS: "Defender for Cloud Apps", Intune: "Microsoft Intune",
}

function num(value: unknown): number | null {
  if (value === null || value === undefined || value === "") return null
  const n = Number(value)
  return Number.isFinite(n) ? n : null
}
const round = (n: number, digits = 1) => Math.round(n * 10 ** digits) / 10 ** digits
const list = (value: unknown): Raw[] => (Array.isArray(value) ? value.filter((v) => v && typeof v === "object") : value && typeof value === "object" ? [value as Raw] : [])

/** The product a Secure Score service belongs to, by the name a reader knows. */
/**
 * The row ID the Secure Score check (MT.1264) gives a control. Most control names are valid as they are
 * (AdminMFAV2 gives MT.1264.AdminMFAV2). Maester allows only letters, digits, dots, underscores and dashes in an
 * instance ID, starting with a letter or digit, up to 128 characters, so the check cleans any other name the same
 * way: "_Turn on audit (EXO)" becomes "Turn-on-audit--EXO-". Two names that end up the same get -2, -3 in the
 * check; that case is not followed here, and such an action simply has no link to a row.
 */
function secureScoreInstanceId(controlName: string): string {
  return controlName.replace(/[^A-Za-z0-9._-]/g, "-").replace(/^[^A-Za-z0-9]+/, "").slice(0, 128)
}

export function scoreProduct(service: unknown): string {
  const key = String(service ?? "").trim()
  if (!key) return "Other"
  if (/^MDA(_|$)/.test(key)) return "Defender for Cloud Apps"
  return SERVICE_NAME[key] || key
}

function changeSince(trend: TrendPoint[], days: number): number | null {
  if (trend.length < 2) return null
  const latest = trend[trend.length - 1]
  const end = Date.parse(latest.date)
  // The newest day that is at least that far back; a shorter history has no answer.
  const earlier = [...trend].reverse().find((p) => (end - Date.parse(p.date)) / 86400000 >= days - 1)
  return earlier ? round(latest.percent - earlier.percent, 2) : null
}

function readSecureScore(raw: Raw | null | undefined): SecureScore | null {
  if (!raw || typeof raw !== "object") return null
  const status = String(raw.Status ?? "")
  const max = num(raw.MaxScore) ?? 0
  const score = num(raw.CurrentScore) ?? 0
  const percent = num(raw.Percentage) ?? (max > 0 ? round((score / max) * 100, 2) : 0)

  const comparative = list(raw.Comparative)
  const similarRaw = comparative.find((c) => c.Basis === "TotalSeats")
  const allRaw = comparative.find((c) => c.Basis === "AllTenants")
  const similarPercent = num(similarRaw?.AveragePercentage)
  const peerByCategory = new Map<string, number>()
  for (const c of list(raw.ComparativeCategories)) {
    const m = num(c.MaxScore), a = num(c.AverageScore)
    if (c.Basis === "TotalSeats" && m && a !== null) peerByCategory.set(String(c.Category), round((a / m) * 100))
  }

  const categories = list(raw.Categories).map((c): ScoreCategory => {
    const cMax = num(c.MaxScore)
    const cScore = num(c.CurrentScore) ?? 0
    return { name: String(c.Category), score: cScore, max: cMax, percent: cMax ? round((cScore / cMax) * 100) : num(c.Percentage), peer: peerByCategory.get(String(c.Category)) ?? null }
  })

  const trend = list(raw.Trend)
    .map((p) => ({ date: String(p.Date ?? ""), percent: num(p.Percentage) }))
    .filter((p): p is TrendPoint => p.percent !== null && !Number.isNaN(Date.parse(p.date)))
    .sort((a, b) => Date.parse(a.date) - Date.parse(b.date))

  const actions = list(raw.Actions).map((a): ScoreAction => {
    const aMax = num(a.MaxScore)
    const aScore = num(a.Score) ?? 0
    const gap = aMax === null ? 0 : Math.max(0, aMax - aScore)
    const s = String(a.Status)
    return {
      id: String(a.Id), rowId: `MT.1264.${secureScoreInstanceId(String(a.Id))}`, title: String(a.Title || a.Id), product: scoreProduct(a.Service),
      status: s === "Completed" || s === "Partial" ? s : "ToAddress", score: aScore, max: aMax, gap: round(gap, 2), gain: max > 0 ? round((gap / max) * 100) : 0,
      userImpact: String(a.UserImpact || ""),
    }
  })
  const open = actions.filter((a) => a.status !== "Completed").sort((a, b) => b.gap - a.gap || a.title.localeCompare(b.title))

  return {
    status, reason: String(raw.Reason ?? ""), asOf: String(raw.CreatedAt ?? "").slice(0, 10), score, max, percent,
    similar: similarPercent === null ? null : { percent: similarPercent, from: num(similarRaw?.SeatSizeFrom), to: num(similarRaw?.SeatSizeTo) },
    comparedAsOf: String(raw.ComparativeAsOf ?? "").slice(0, 10) === String(raw.CreatedAt ?? "").slice(0, 10) ? "" : String(raw.ComparativeAsOf ?? "").slice(0, 10),
    allTenants: num(allRaw?.AveragePercentage), categories, trend, change30: changeSince(trend, 30), change90: changeSince(trend, 90),
    actions, open, gap: round(open.reduce((sum, a) => sum + a.gap, 0), 2), unscored: list(raw.UnscoredActions).length,
  }
}

/** What the result holds of Microsoft's scores, or null when the run did not ask for any. */
export function microsoftScores(result: Raw | null | undefined): MicrosoftScores | null {
  const raw = result?.MicrosoftScores
  if (!raw || typeof raw !== "object") return null
  const secureScore = readSecureScore(raw.SecureScore)
  const azure = readAzure(raw.AzureSecureScore)
  const devices = readDevices(raw.DefenderForEndpoint)
  if (!secureScore && !azure && !devices) return null
  const placeholders: MicrosoftScores["placeholders"] = []
  if (!secureScore) placeholders.push({ key: "secure", name: "Microsoft Secure Score", note: "Not connected. This run did not ask for it (MicrosoftScores: SecureScore)." })
  // The Azure and Defender for Endpoint scores are extras a run asks for with its own switches. A run that did not
  // ask gets no card for them: the page shows what was measured, not what could have been.
  return { secureScore, azure, devices, placeholders }
}

function readAzure(raw: Raw | null | undefined): AzureScore | null {
  if (!raw || typeof raw !== "object") return null
  const subscriptions = list(raw.Subscriptions).map((s) => ({
    id: String(s.SubscriptionId ?? ""), name: String(s.Name || s.SubscriptionId || ""), score: num(s.CurrentScore) ?? 0, max: num(s.MaxScore) ?? 0, percent: num(s.Percentage),
  }))
  return { status: String(raw.Status || "Error"), reason: String(raw.Reason ?? ""), percent: num(raw.Percentage), subscriptions }
}

function readDevices(raw: Raw | null | undefined): DeviceScores | null {
  if (!raw || typeof raw !== "object") return null
  return {
    status: String(raw.Status || "Error"), reason: String(raw.Reason ?? ""), exposure: num(raw.ExposureScore), level: String(raw.ExposureLevel ?? ""),
    exposureAsOf: String(raw.ExposureAsOf ?? "").slice(0, 10), devices: num(raw.DeviceScore), devicesAsOf: String(raw.DeviceScoreAsOf ?? "").slice(0, 10),
  }
}

/** The projects the open actions fall into: one per product, largest gain first. */
export function scoreProjects(score: SecureScore): { product: string; open: ScoreAction[]; total: number; gap: number; gain: number }[] {
  const byProduct = new Map<string, ScoreAction[]>()
  for (const a of score.actions) byProduct.set(a.product, [...(byProduct.get(a.product) || []), a])
  return [...byProduct.entries()]
    .map(([product, all]) => {
      const open = all.filter((a) => a.status !== "Completed").sort((a, b) => b.gap - a.gap)
      const gap = round(open.reduce((sum, a) => sum + a.gap, 0), 2)
      return { product, open, total: all.length, gap, gain: score.max > 0 ? round((gap / score.max) * 100) : 0 }
    })
    .filter((p) => p.open.length > 0)
    .sort((a, b) => b.gap - a.gap || a.product.localeCompare(b.product))
}

/**
 * The one place that names how a check points at the Secure Score action that scores the same setting: one of
 * its Control values reads "<this key>:<Microsoft's control ID>". No check carries such a value until the
 * mapping exists in Maester; until then nothing matches and the panel is unchanged.
 */
export const SECURE_SCORE_CONTROL_KEY = "secure-score"

export interface MatchedCheck { id: string; result: string }

/** Control ID to the checks of the run that test what that Secure Score action scores. */
export function checksByControl(rows: { Id: string; Result: string; ParentId: string | null; Control: string[] }[]): Map<string, MatchedCheck[]> {
  const prefix = `${SECURE_SCORE_CONTROL_KEY}:`
  const out = new Map<string, MatchedCheck[]>()
  for (const row of rows) {
    if (row.Result === "NotRun" || row.ParentId === "MT.1264" || row.Id === "MT.1264") continue
    for (const control of row.Control) {
      if (!control.startsWith(prefix)) continue
      const id = control.slice(prefix.length).trim()
      if (!id) continue
      const list = out.get(id) ?? []
      list.push({ id: row.Id, result: row.Result })
      out.set(id, list)
    }
  }
  return out
}
