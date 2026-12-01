/**
 * 30.11.2026: Projektion von CTL und Ausdauerwert auf Basis von Kiras Wochenplan – im Vergleich zum aktuellen Plan
 * in der Simulation. CTL aus der Cockpit-Simulation (Kern-Formeln), Ausdauerwert mit der Näherung aus lib/ctlModel
 * (Start = letzter Garmin-Wert; Fehler ca. ±130 nach 7 Tagen, ±200 nach 28 Tagen).
 */
import { esStep, windowMean, ES_MODEL } from '../lib/ctlModel';

type Reihe = { date: string; ctl: number; load: number }[];

function esReihe(start: number, hist: number[], loads: number[]): number[] {
  let es = start;
  const s = [...hist];
  return loads.map((l, i) => {
    if (i > 0) {
      s.push(Math.max(0, l));
      es = esStep(es, Math.max(0, l), windowMean(s, ES_MODEL.win));
    }
    return es;
  });
}

const f0 = (v: number) => Math.round(v).toLocaleString('de-DE');
const vz = (v: number) => (v >= 0 ? '+' : '−') + Math.abs(Math.round(v)).toLocaleString('de-DE');
const tagK = (d: string) => `${['So', 'Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa'][new Date(d + 'T12:00:00').getDay()]} ${d.slice(8, 10)}.${d.slice(5, 7)}.`;

function Linien({ titel, a, b, farbe, labels }: { titel: string; a: number[]; b: number[]; farbe: string; labels: string[] }) {
  const W = 300, H = 90, P = 4;
  const alle = [...a, ...b].filter(Number.isFinite);
  if (alle.length < 2) return null;
  let lo = Math.min(...alle), hi = Math.max(...alle);
  if (hi - lo < 1) { hi += 1; lo -= 1; }
  const x = (i: number) => P + (i * (W - 2 * P)) / Math.max(1, a.length - 1);
  const y = (v: number) => P + (H - 2 * P) * (1 - (v - lo) / (hi - lo));
  const pfad = (r: number[]) => r.map((v, i) => `${i ? 'L' : 'M'}${x(i).toFixed(1)},${y(v).toFixed(1)}`).join(' ');
  return (
    <div className="min-w-0">
      <div className="flex items-baseline justify-between text-2xs text-ink-muted">
        <span>{titel}</span>
        <span className="tnum">{f0(lo)}–{f0(hi)}</span>
      </div>
      <svg viewBox={`0 0 ${W} ${H}`} className="w-full h-20" preserveAspectRatio="none" role="img" aria-label={titel}>
        <path d={pfad(b)} fill="none" stroke="currentColor" className="text-ink-dim" strokeWidth={1.5} strokeDasharray="4 3" vectorEffect="non-scaling-stroke" />
        <path d={pfad(a)} fill="none" stroke={farbe} strokeWidth={2} vectorEffect="non-scaling-stroke" />
      </svg>
      <div className="flex justify-between text-2xs text-ink-dim tnum"><span>{labels[0]}</span><span>{labels[labels.length - 1]}</span></div>
    </div>
  );
}

export function PlanProjektion({ kira, aktuell, esStart, loadHistory }: { kira: Reihe; aktuell: Reihe; esStart: { date: string; value: number } | null; loadHistory: number[] }) {
  if (kira.length < 2 || aktuell.length !== kira.length) return null;
  const n = kira.length;
  // Ende der ersten Kalenderwoche (Sonntag) im Fenster
  const iSo = kira.findIndex((r) => new Date(r.date + 'T12:00:00').getDay() === 0);
  const ctlK = kira.map((r) => r.ctl), ctlA = aktuell.map((r) => r.ctl);
  const esK = esStart ? esReihe(esStart.value, loadHistory, kira.map((r) => r.load)) : [];
  const esA = esStart ? esReihe(esStart.value, loadHistory, aktuell.map((r) => r.load)) : [];
  const punkte = [0, ...(iSo > 0 ? [iSo] : []), n - 1];
  const labels = kira.map((r) => tagK(r.date));
  return (
    <div className="mt-3 rounded-md border border-border p-3" data-testid="plan-projektion">
      <div className="flex flex-wrap items-baseline justify-between gap-2">
        <span className="text-xs font-semibold text-ink">Projektion mit Kiras Vorschlag</span>
        <span className="text-2xs text-ink-dim">
          <span className="inline-block w-4 border-t-2 border-accent align-middle mr-1" />Kira ·{' '}
          <span className="inline-block w-4 border-t border-dashed border-ink-dim align-middle mx-1" />aktueller Plan
        </span>
      </div>
      <div className="mt-2 overflow-x-auto">
        <table className="w-full text-2xs tnum">
          <thead>
            <tr className="text-ink-dim">
              <th className="text-left font-normal pr-2"></th>
              {punkte.map((i) => <th key={i} className="text-right font-normal px-1">{i === 0 ? 'heute' : tagK(kira[i].date)}</th>)}
              <th className="text-right font-normal pl-2">Δ zum aktuellen Plan</th>
            </tr>
          </thead>
          <tbody>
            <tr className="border-t border-border">
              <td className="text-ink-muted pr-2">CTL</td>
              {punkte.map((i) => <td key={i} className="text-right text-ink px-1">{f0(ctlK[i])}</td>)}
              <td className={`text-right pl-2 ${ctlK[n - 1] - ctlA[n - 1] >= 0 ? 'text-green-300' : 'text-orange-300'}`}>{vz(ctlK[n - 1] - ctlA[n - 1])}</td>
            </tr>
            {esStart && (
              <tr className="border-t border-border">
                <td className="text-ink-muted pr-2">Ausdauerwert</td>
                {punkte.map((i) => <td key={i} className="text-right text-ink px-1">{f0(esK[i])}</td>)}
                <td className={`text-right pl-2 ${esK[n - 1] - esA[n - 1] >= 0 ? 'text-green-300' : 'text-orange-300'}`}>{vz(esK[n - 1] - esA[n - 1])}</td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
      <div className="mt-2 grid gap-3 sm:grid-cols-2">
        <Linien titel={`CTL ${f0(ctlK[0])} → ${f0(ctlK[n - 1])} (${vz(ctlK[n - 1] - ctlK[0])})`} a={ctlK} b={ctlA} farbe="#3FA0F0" labels={labels} />
        {esStart && <Linien titel={`Ausdauerwert ${f0(esK[0])} → ${f0(esK[n - 1])} (${vz(esK[n - 1] - esK[0])})`} a={esK} b={esA} farbe="#4ADE80" labels={labels} />}
      </div>
      <p className="mt-1 text-2xs text-ink-dim">
        CTL aus der Cockpit-Simulation, Ausdauerwert als Näherung ab dem Garmin-Wert{esStart ? ` vom ${tagK(esStart.date)}` : ''} (üblicher Fehler ±130 nach 7 Tagen, ±200 nach 4 Wochen; lange Touren lässt Garmin stärker springen).
      </p>
    </div>
  );
}
