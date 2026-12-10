// The Microsoft scores panel: the scores Microsoft computes for the tenant, beside Maester's own pass rate.
// The overview shows a short version; the Microsoft scores page shows all of it. Nothing is drawn for a run
// that did not ask for the scores.

import { useMemo } from "react"
import { Link } from "@/lib/router"
import { checksByControl, microsoftScores, scoreProjects, type AzureScore, type DeviceScores, type MicrosoftScores, type ScoreAction, type SecureScore, type TrendPoint } from "@/lib/microsoftScores"
import { useReport } from "@/components/report/ReportContext"

const fmt = (n: number | null | undefined, digits = 1) => (n === null || n === undefined ? "–" : String(Math.round(n * 10 ** digits) / 10 ** digits))

/** Whether the tenant is ahead of, close behind or well behind the comparison. Ten points is this report's line. */
function band(own: number | null, peer: number | null): "good" | "near" | "behind" | "none" {
  if (own === null || peer === null) return "none"
  const d = own - peer
  return d >= 0 ? "good" : d > -10 ? "near" : "behind"
}

function Gap({ own, peer }: { own: number | null; peer: number | null }) {
  if (own === null || peer === null) return <span className="mt-muted">–</span>
  const d = Math.round((own - peer) * 10) / 10
  return <span className={`mt-ms-gap ${band(own, peer)}`} title="Percentage points against organizations of a similar size">{d > 0 ? "+" : ""}{d}</span>
}

const STATUS_LABEL: Record<string, string> = { NotAuthorized: "Not authorized", NoData: "No data", NotConnected: "Not connected", NotLicensed: "Not licensed" }

/** A source the run asked for and could not read: says why, never a zero. */
export function ScoreUnavailable({ score, name = "Microsoft Secure Score" }: { score: { status: string; reason: string }; name?: string }) {
  return (
    <div className="mt-card mt-pad mt-ms-off">
      <b>{name}</b>
      <span className="mt-badge">{STATUS_LABEL[score.status] || "Not available"}</span>
      <p className="mt-note">{score.reason || "The score could not be read in this run."}</p>
    </div>
  )
}

export function AzureScoreTile({ score }: { score: AzureScore }) {
  if (score.status !== "Available") return <ScoreUnavailable score={score} name="Azure secure score" />
  const lowest = score.subscriptions.find((s) => s.percent !== null)
  return (
    <div className="mt-card mt-pad mt-ms-head">
      <span className="k">Azure secure score</span>
      <div className="v"><b className="mt-num">{fmt(score.percent, 1)}%</b><span className="mt-muted mt-num">{score.subscriptions.length} {score.subscriptions.length === 1 ? "subscription" : "subscriptions"}</span></div>
      <div className="mt-ms-track" role="img" aria-label={`Azure secure score ${fmt(score.percent)} percent`}><i style={{ width: `${Math.max(0, Math.min(100, score.percent ?? 0))}%` }} /></div>
      <p className="mt-note">Defender for Cloud, combined across subscriptions by its weights.{lowest && score.subscriptions.length > 1 ? ` Lowest: ${lowest.name} at ${fmt(lowest.percent, 1)}%.` : ""}</p>
    </div>
  )
}

export function DeviceScoresTile({ score }: { score: DeviceScores }) {
  if (score.status !== "Available") return <ScoreUnavailable score={score} name="Defender for Endpoint scores" />
  const tone = score.level === "Low" ? "good" : score.level === "Medium" ? "near" : score.level === "High" ? "behind" : "none"
  return (
    <div className="mt-card mt-pad mt-ms-head">
      <span className="k">Defender for Endpoint</span>
      <div className="v"><b className="mt-num">{fmt(score.exposure, 1)}</b><span className="mt-muted">exposure score{score.level ? <> · <span className={`mt-ms-gap ${tone}`} style={{ minWidth: 0 }}>{score.level}</span></> : null}</span></div>
      <div className="mt-ms-track" role="img" aria-label={`Exposure score ${fmt(score.exposure)} of 100`}><i className={tone} style={{ width: `${Math.max(0, Math.min(100, score.exposure ?? 0))}%` }} /></div>
      <dl className="mt-ms-cmp">
        <dt>Secure Score for Devices</dt><dd className="mt-num">{score.devices === null ? "–" : `${fmt(score.devices, 1)} points`}</dd>
      </dl>
      <p className="mt-note">Exposure runs from 0 to 100 and lower is better; Microsoft's bands are low under 30, medium to 69, high from 70. The device score is in points and higher is better.</p>
    </div>
  )
}

/** The tiles beside Secure Score: the two other sources when the run asked for them. A source it did not ask for gets no tile. */
export function ScoreOtherTiles({ scores }: { scores: MicrosoftScores }) {
  return (
    <>
      {scores.azure && <AzureScoreTile score={scores.azure} />}
      {scores.devices && <DeviceScoresTile score={scores.devices} />}
      <ScorePlaceholders items={scores.placeholders} />
    </>
  )
}

export function AzureSubscriptions({ score }: { score: AzureScore }) {
  return (
    <div className="mt-tablewrap">
      <table className="mt-table">
        <thead><tr><th>Subscription</th><th>Score</th><th>Points</th></tr></thead>
        <tbody>
          {score.subscriptions.map((s) => (
            <tr key={s.id || s.name}>
              <td>{s.name}</td>
              <td className="mt-num">{s.percent === null ? "–" : `${fmt(s.percent, 1)}%`}</td>
              <td className="mt-num">{fmt(s.score, 2)} of {fmt(s.max, 2)}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}

export function ScoreHeadline({ score }: { score: SecureScore }) {
  const range = score.similar && score.similar.from !== null && score.similar.to !== null ? ` (${score.similar.from} to ${score.similar.to} seats)` : ""
  return (
    <div className="mt-card mt-pad mt-ms-head">
      <span className="k">Microsoft Secure Score</span>
      <div className="v"><b className="mt-num">{fmt(score.percent, 1)}%</b><span className="mt-muted mt-num">{fmt(score.score, 2)} of {fmt(score.max, 2)} points</span></div>
      <div className="mt-ms-track" role="img" aria-label={`Secure Score ${fmt(score.percent)} percent`}>
        <i className={score.similar ? band(score.percent, score.similar.percent) : undefined} style={{ width: `${Math.max(0, Math.min(100, score.percent))}%` }} />
        {score.similar && <em style={{ left: `${Math.max(0, Math.min(100, score.similar.percent))}%` }} title={`Similar size: ${fmt(score.similar.percent)}%`} />}
      </div>
      <dl className="mt-ms-cmp">
        {score.similar && <><dt>Similar size{range}</dt><dd className="mt-num">{fmt(score.similar.percent)}% <Gap own={score.percent} peer={score.similar.percent} /></dd></>}
        {score.allTenants !== null && <><dt>All tenants</dt><dd className="mt-num">{fmt(score.allTenants)}% <Gap own={score.percent} peer={score.allTenants} /></dd></>}
        <dt>Open actions</dt><dd className="mt-num">{score.open.length} of {score.actions.length}, worth {fmt(score.gap, 2)} points</dd>
      </dl>
      <p className="mt-note">Microsoft's figures for {score.asOf || "this run"}.{score.similar ? " The marker on the bar is the average for organizations of a similar size." : " Microsoft gave no comparison with this score."}{score.comparedAsOf ? ` The comparison is from ${score.comparedAsOf}.` : ""}</p>
    </div>
  )
}

export function ScoreTrend({ points, change30, change90 }: { points: TrendPoint[]; change30: number | null; change90: number | null }) {
  if (points.length < 2) return <p className="mt-note">This run holds one day of Secure Score, so there is no trend yet. Microsoft keeps up to 90 days.</p>
  const w = 520, h = 96, pad = 6
  const values = points.map((p) => p.percent)
  const lo = Math.min(...values), hi = Math.max(...values)
  const span = hi - lo || 1
  const x = (i: number) => pad + (i * (w - 2 * pad)) / (points.length - 1)
  const y = (v: number) => h - pad - ((v - lo) * (h - 2 * pad)) / span
  const path = points.map((p, i) => `${i ? "L" : "M"}${x(i).toFixed(1)} ${y(p.percent).toFixed(1)}`).join(" ")
  const first = points[0], last = points[points.length - 1]
  const label = (d: number | null, days: number) => (d === null ? null : <span key={days} className={`mt-ms-chg ${d > 0 ? "good" : d < 0 ? "bad" : ""}`}>{d > 0 ? "↗" : d < 0 ? "↘" : "→"} {Math.abs(d)} in {days} days</span>)
  return (
    <div className="mt-ms-trend">
      <div className="mt-sechead"><span className="mt-note">Secure Score, {points.length} days: {first.date.slice(0, 10)} to {last.date.slice(0, 10)}</span><span className="mt-ms-chgs">{label(change30, 30)}{label(change90, 90)}</span></div>
      <svg className="mt-trend" viewBox={`0 0 ${w} ${h}`} width={w} height={h} role="img" aria-label={`Secure Score from ${fmt(first.percent)}% to ${fmt(last.percent)}% over ${points.length} days`} preserveAspectRatio="none">
        <path d={path} fill="none" stroke="var(--mt-ember)" strokeWidth="2" vectorEffect="non-scaling-stroke" />
        <circle cx={x(points.length - 1)} cy={y(last.percent)} r="3" fill="var(--mt-ember)" />
      </svg>
      <div className="mt-ms-axis mt-num"><span>{fmt(first.percent)}%</span><span>{fmt(last.percent)}%</span></div>
    </div>
  )
}

export function ScoreCategories({ score }: { score: SecureScore }) {
  if (!score.categories.length) return null
  return (
    <div className="mt-ms-cats">
      {score.categories.map((c) => (
        <div key={c.name} className="mt-ms-cat">
          <span className="nm">{c.name}</span>
          <span className="mt-ms-track" role="img" aria-label={`${c.name}: ${fmt(c.percent)} percent${c.peer !== null ? `, similar size ${fmt(c.peer)} percent` : ""}`}>
            <i className={band(c.percent, c.peer)} style={{ width: `${Math.max(0, Math.min(100, c.percent ?? 0))}%` }} />
            {c.peer !== null && <em style={{ left: `${Math.max(0, Math.min(100, c.peer))}%` }} title={`Similar size: ${fmt(c.peer)}%`} />}
          </span>
          <span className="mt-num pc">{c.percent === null ? "–" : `${fmt(c.percent)}%`}</span>
          <span className="mt-num pts mt-muted">{fmt(c.score, 2)}{c.max !== null ? ` of ${fmt(c.max, 2)}` : ""}</span>
          <Gap own={c.percent} peer={c.peer} />
        </div>
      ))}
    </div>
  )
}

export function ScoreActions({ actions, limit }: { actions: ScoreAction[]; limit?: number }) {
  const { model, openTest } = useReport()
  const shown = limit ? actions.slice(0, limit) : actions
  if (!shown.length) return <p className="mt-note">Every scored action is complete.</p>
  const ids = shown.map((a) => a.rowId).filter((id) => model.byId.has(id))
  // Maester checks that test what an action scores, so the finding is shown once, with the action.
  const matched = useMemo(() => checksByControl(model.rows), [model.rows])
  return (
    <div className="mt-tablewrap">
      <table className="mt-table mt-ms-actions">
        <thead><tr><th>Action</th><th>Product</th><th>Points</th><th>Gain</th><th>User impact</th></tr></thead>
        <tbody>
          {shown.map((a) => {
            const hasRow = model.byId.has(a.rowId)
            return (
              <tr key={a.id} className={hasRow ? "click" : undefined} onClick={hasRow ? () => openTest(a.rowId, ids) : undefined}>
                <td className="ttl">{hasRow ? <button type="button" className="mt-ms-open" onClick={(e) => { e.stopPropagation(); openTest(a.rowId, ids) }}>{a.title}</button> : a.title}
                  {(matched.get(a.id) ?? []).map((c) => (
                    <button key={c.id} type="button" className={`mt-ms-check ${c.result === "Passed" ? "good" : c.result === "Failed" ? "bad" : ""}`} title={`Maester check ${c.id} tests this setting: ${c.result}`} onClick={(e) => { e.stopPropagation(); openTest(c.id, [c.id]) }}>{c.id} · {c.result}</button>
                  ))}
                </td>
                <td>{a.product}</td>
                <td className="mt-num">{fmt(a.score, 2)}{a.max !== null ? ` of ${fmt(a.max, 2)}` : ""}</td>
                <td className="mt-num"><b>+{fmt(a.gain)}%</b></td>
                <td>{a.userImpact || <span className="mt-muted">Not stated</span>}</td>
              </tr>
            )
          })}
        </tbody>
      </table>
    </div>
  )
}

export function ScoreProjects({ score }: { score: SecureScore }) {
  const projects = scoreProjects(score)
  if (!projects.length) return null
  const top = Math.max(...projects.map((p) => p.gap), 1)
  return (
    <div className="mt-grid mt-g3">
      {projects.map((p) => (
        <div key={p.product} className="mt-card mt-ms-proj">
          <div className="top"><b>{p.product}</b><span className="mt-num">+{fmt(p.gain)}%</span></div>
          <span className="mt-ms-track"><i style={{ width: `${(p.gap / top) * 100}%` }} /></span>
          <span className="mt-muted mt-num">{p.open.length} of {p.total} actions open · {fmt(p.gap, 2)} points</span>
          <ul>{p.open.slice(0, 3).map((a) => <li key={a.id}>{a.title}</li>)}</ul>
        </div>
      ))}
    </div>
  )
}

export function ScorePlaceholders({ items }: { items: { key: string; name: string; note: string }[] }) {
  return (
    <>
      {items.map((p) => (
        <div key={p.key} className="mt-card mt-pad mt-ms-off">
          <b>{p.name}</b>
          <span className="mt-badge">Not connected</span>
          <p className="mt-note">{p.note}</p>
        </div>
      ))}
    </>
  )
}

/** The short version, for the overview. */
export function MicrosoftScoresSection() {
  const { model } = useReport()
  const scores = microsoftScores(model.result)
  if (!scores) return null
  const score = scores.secureScore
  const available = score?.status === "Available"
  const others = Boolean(scores.azure || scores.devices)
  return (
    <section className="mt-sec">
      <div className="mt-sechead"><h2 className="mt-h2">Microsoft scores</h2><Link to="/scores">Trend, projects and every action →</Link></div>
      {!available || !score ? <div className="mt-grid mt-g3">{score && <ScoreUnavailable score={score} />}<ScoreOtherTiles scores={scores} /></div> : (
        <>
          {others && <div className="mt-grid mt-g3" style={{ marginBottom: 14 }}>{scores.azure && <AzureScoreTile score={scores.azure} />}{scores.devices && <DeviceScoresTile score={scores.devices} />}</div>}
          <div className="mt-ms-top">
            <ScoreHeadline score={score} />
            <div className="mt-card mt-pad mt-sec">
              <div className="mt-sechead"><h3 className="mt-h2" style={{ fontSize: 15 }}>By category, against similar-size organizations</h3></div>
              <ScoreCategories score={score} />
              <p className="mt-note">Green: at or ahead. Amber: within 10 points behind. Red: further behind. The colours are this report's, not a Microsoft rating.</p>
            </div>
          </div>
          {score.open.length > 0 && (
            <>
              <div className="mt-sechead"><h3 className="mt-h2" style={{ fontSize: 15 }}>Actions worth the most</h3><span className="mt-note">Gain is the share of the maximum score the action is worth.</span></div>
              <ScoreActions actions={score.open} limit={5} />
            </>
          )}
        </>
      )}
      <p className="mt-note">Microsoft computes these scores; Maester only reports them. They do not change the result of any test.</p>
    </section>
  )
}
