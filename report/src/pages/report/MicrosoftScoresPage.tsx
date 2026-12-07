// The Microsoft scores page: everything the run holds of the scores Microsoft computes for the tenant.

import { microsoftScores } from "@/lib/microsoftScores"
import { useReport } from "@/components/report/ReportContext"
import { Footer } from "@/components/report/lists"
import { AzureSubscriptions, ScoreActions, ScoreCategories, ScoreHeadline, ScoreOtherTiles, ScoreProjects, ScoreTrend, ScoreUnavailable } from "@/components/report/microsoftScores"
import { formatDate } from "@/components/report/ui"

export default function MicrosoftScoresPage() {
  const { model } = useReport()
  const scores = microsoftScores(model.result)
  const score = scores?.secureScore ?? null
  if (!scores) {
    return (
      <div className="mt-wrap">
        <div className="mt-head">
          <h1 className="mt-h1">Microsoft scores</h1>
          <p className="mt-lead">This run did not include the scores Microsoft computes for the tenant. To include them, list them in <code>GlobalSettings</code> in <code>maester-config.json</code>, for example <code>"MicrosoftScores": [ "SecureScore" ]</code>. <code>SecureScore</code> needs a sign-in with <code>SecurityEvents.Read.All</code>; <code>AzureSecureScore</code> and <code>DefenderForEndpoint</code> need an Azure session.</p>
        </div>
        <Footer />
      </div>
    )
  }
  const available = score?.status === "Available"
  const behind = score?.similar ? Math.round((score.similar.percent - score.percent) * 10) / 10 : null
  return (
    <div className="mt-wrap">
      <div className="mt-head">
        <div className="mt-eyebrow">Microsoft scores · {formatDate(model.result.ExecutedAt, true)}</div>
        <h1 className="mt-h1">{available && score ? `Secure Score is ${Math.round(score.percent * 10) / 10}%` : "Microsoft scores"}</h1>
        <p className="mt-lead">
          {available && score
            ? <>{score.open.length} of {score.actions.length} scored actions are open, worth {score.gap} points.{behind !== null && behind > 0 ? <> Organizations of a similar size average <b>{score.similar!.percent}%</b>, {behind} points ahead.</> : behind !== null ? <> That is at or ahead of organizations of a similar size ({score.similar!.percent}%).</> : null}</>
            : "The scores Microsoft computes for the tenant, beside Maester's own results."}
        </p>
      </div>

      <div className="mt-grid mt-g3">
        {available && score ? <ScoreHeadline score={score} /> : score ? <ScoreUnavailable score={score} /> : null}
        <ScoreOtherTiles scores={scores} />
      </div>

      {scores.azure?.status === "Available" && scores.azure.subscriptions.length > 0 && (
        <section className="mt-sec">
          <div className="mt-sechead"><h2 className="mt-h2">Azure secure score by subscription</h2><span className="mt-note">Lowest first.</span></div>
          <AzureSubscriptions score={scores.azure} />
          <p className="mt-note">Defender for Cloud scores each subscription the account can read. The combined figure weights them as Defender for Cloud does, so it is not the average of the rows.</p>
        </section>
      )}

      {available && score && (
        <>
          <section className="mt-sec">
            <div className="mt-sechead"><h2 className="mt-h2">How the score has moved</h2></div>
            <div className="mt-card mt-pad"><ScoreTrend points={score.trend} change30={score.change30} change90={score.change90} /></div>
            <p className="mt-note">The maximum changes when Microsoft adds or retires actions, so the percentage can move without a change in the tenant.</p>
          </section>

          <section className="mt-sec">
            <div className="mt-sechead"><h2 className="mt-h2">By category, against similar-size organizations</h2></div>
            <div className="mt-card mt-pad"><ScoreCategories score={score} /></div>
            <p className="mt-note">The marker is the similar-size average. Green: at or ahead. Amber: within 10 points behind. Red: further behind. The colours are this report's, not a Microsoft rating. Microsoft publishes the per-category averages with the score but does not describe them in its reference, so treat them as indicative.</p>
          </section>

          <section className="mt-sec">
            <div className="mt-sechead"><h2 className="mt-h2">Where the points are</h2><span className="mt-note">Open actions by product, largest gain first.</span></div>
            <ScoreProjects score={score} />
            <p className="mt-note">Grouping by product is this report's convention. Microsoft assigns each action to a product.</p>
          </section>

          <section className="mt-sec">
            <div className="mt-sechead"><h2 className="mt-h2">Open actions</h2><span className="mt-note">{score.open.length} open. Gain is the share of the maximum score the action is worth.</span></div>
            <ScoreActions actions={score.open} />
            {score.unscored > 0 && <p className="mt-note">Microsoft publishes {score.unscored} further {score.unscored === 1 ? "action that is" : "actions that are"} not part of this tenant's score.</p>}
          </section>
        </>
      )}
      <p className="mt-note">Microsoft computes these scores; Maester only reports them. They cover the settings Microsoft scores and are not a complete security assessment. They do not change the result of any test.</p>
      <Footer />
    </div>
  )
}
