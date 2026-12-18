/**
 * 29.11.2026: Vorschau auf morgen in der Erholungsuhr – was ist geplant, was passt mit der projizierten Erholung?
 * Quelle: Vorausblick vom Mac (Extras „prognose“: Plan, ATL/CTL/ACWR, geschätzte Bereitschaft je Tag).
 * Erwartetes Votum mit denselben Regeln wie das Tagesvotum (Readiness-Basis, ACWR-Deckel aus src/kern),
 * Soll-Rahmen mit lastEmpfehlung (Kern). Es ist eine Vorschau – das echte Votum kommt morgen früh aus den Morgenwerten.
 */
import { useEffect, useState } from 'react';
import { lastEmpfehlung } from '../kern/soll';
import { ladeTage } from '../lib/recoveryPrice';
import { fetchExtras } from '../lib/extras';
import { useErfahrung } from '../lib/useErfahrung';
import { ACWR_HIGH, ACWR_WARN, VOTE_LABEL, VOTE_ORDER, type Vote } from '../kern/votumRegeln';

export type VbTag = { datum: string; tag?: string; last?: number; atl?: number; ctl?: number; acwr?: number; sport: string; zone: string; fest?: boolean; bereitschaft?: number };

const fmt = (v: number, d = 0) => v.toLocaleString('de-DE', { minimumFractionDigits: d, maximumFractionDigits: d });
const FARBE: Record<Vote, string> = { QUALITY: 'text-blue-300', TRAIN: 'text-green-300', EASY: 'text-yellow-300', REST: 'text-red-300' };

function anspruch(t: VbTag): Vote {
  const z = String(t.zone || '').toUpperCase();
  const l = t.last ?? 0;
  if (l <= 0 || /OFF/.test(z) || /^off$/i.test(t.sport || '')) return 'REST';
  if (/Z[45]/.test(z) || l >= 200) return 'QUALITY';
  if (/Z3/.test(z) || l >= 120) return 'TRAIN';
  return 'EASY';
}

export function MorgenVorschau({ tage, basis, erstellt }: { tage: VbTag[]; basis: number; erstellt?: string }) {
  const baender = useErfahrung()?.baender ?? null;
  const heuteIso = new Date().toLocaleDateString('sv-SE');
  const m = new Date(heuteIso + 'T12:00:00');
  m.setDate(m.getDate() + 1);
  const morgenIso = m.toLocaleDateString('sv-SE');
  const morgen = tage.find((t) => t.datum.slice(0, 10) === morgenIso);
  const heute = tage.find((t) => t.datum.slice(0, 10) === heuteIso);
  if (!morgen) return null;
  const br = morgen.bereitschaft ?? null;
  // Erwartetes Votum: Readiness-Basis wie im Kern, dann ACWR (Stand nach heute) als Deckel
  let vote: Vote | null = br == null ? null : br >= 75 ? 'QUALITY' : br >= 55 ? 'TRAIN' : br >= 40 ? 'EASY' : 'REST';
  const acwr = heute?.acwr ?? null;
  const gruende: string[] = [];
  if (br != null) gruende.push(`Bereitschaft ≈ ${fmt(br)}${Number.isFinite(basis) ? ` (Basis ~${fmt(basis)})` : ''}`);
  if (vote && acwr != null && acwr > ACWR_HIGH && VOTE_ORDER.indexOf(vote) > VOTE_ORDER.indexOf('EASY')) { vote = 'EASY'; gruende.push(`ACWR ${fmt(acwr, 2)} > 1,5 → höchstens Easy`); }
  else if (vote && acwr != null && acwr > ACWR_WARN && vote === 'QUALITY') { vote = 'TRAIN'; gruende.push(`ACWR ${fmt(acwr, 2)} > 1,3 → keine Qualität`); }
  else if (acwr != null) gruende.push(`ACWR ${fmt(acwr, 2)}`);
  const rahmen = vote && heute?.atl != null && heute?.ctl != null
    ? lastEmpfehlung({ vote } as any, { atlPost: heute.atl, ctlPost: heute.ctl } as any, baender)
    : null;
  const plan = anspruch(morgen);
  const planText = plan === 'REST' ? 'Ruhetag' : `${fmt(morgen.last ?? 0)} ESS ${morgen.sport || ''}${morgen.zone ? ' ' + morgen.zone : ''}`.trim();
  let rat: { text: string; ton: string } | null = null;
  if (vote) {
    const zuViel = VOTE_ORDER.indexOf(plan) > VOTE_ORDER.indexOf(vote);
    const ueberRahmen = rahmen && (morgen.last ?? 0) > rahmen.max && rahmen.max > 0;
    if (plan === 'REST') rat = { text: vote === 'REST' ? 'Ruhetag passt.' : `Ruhetag geplant – dein Körper könnte ${VOTE_LABEL[vote]} vertragen, Ruhe ist trotzdem in Ordnung.`, ton: 'text-ink' };
    else if (zuViel && vote === 'REST') rat = { text: 'Eher Ruhetag oder 20–30 min Mobility – die geplante Einheit lieber verschieben.', ton: 'text-orange-300' };
    else if (zuViel) rat = { text: `Eher ${VOTE_LABEL[vote]}${rahmen && rahmen.max > 0 ? `: ${rahmen.min}–${rahmen.max} ESS` : ''}${vote === 'EASY' ? ' in Z1–Z2' : ''} – Plan entschärfen oder mit einem lockeren Tag tauschen.`, ton: 'text-orange-300' };
    else if (ueberRahmen) rat = { text: `Intensität passt, nur etwas zu lang: auf ${rahmen!.min}–${rahmen!.max} ESS kürzen.`, ton: 'text-yellow-300' };
    else rat = { text: `Plan passt zum erwarteten Votum${rahmen && rahmen.max > 0 ? ` (Rahmen ${rahmen.min}–${rahmen.max} ESS)` : ''}.`, ton: 'text-green-300' };
  }
  const wt = ['So', 'Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa'][m.getDay()];
  return (
    <div className="panel-raised p-4 border-l-4 border-l-accent" data-testid="morgen-vorschau">
      <div className="flex items-baseline justify-between gap-2">
        <span className="text-sm font-semibold text-ink">Ausblick morgen · {wt} {m.getDate()}.{String(m.getMonth() + 1).padStart(2, '0')}.</span>
        {vote && <span className={`text-xs font-semibold ${FARBE[vote]}`}>erwartet {VOTE_LABEL[vote]}</span>}
      </div>
      <p className="mt-1 text-xs text-ink tnum">
        Geplant: {planText}{morgen.fest ? ' (fest)' : ''} · Anspruch {VOTE_LABEL[plan]}
      </p>
      {rat && <p className={`mt-0.5 text-xs ${rat.ton}`}>{rat.text}</p>}
      {gruende.length > 0 && <p className="mt-0.5 text-2xs text-ink-dim tnum">{gruende.join(' · ')}</p>}
      <p className="mt-0.5 text-2xs text-ink-dim">Vorschau aus Kiras Vorausblick{erstellt && /^\d{4}-\d{2}-\d{2}/.test(erstellt) ? ` (Stand ${erstellt.slice(8, 10)}.${erstellt.slice(5, 7)}. ${erstellt.slice(11, 16)})` : ''} – das echte Votum kommt morgen früh aus deinen Morgenwerten.</p>
    </div>
  );
}

/** Basis = Ø Bereitschaft der letzten 28 Tage vor heute (ohne Krankheitstage) – wie in der Erholungsuhr. */
function basisAus(tage: { krank?: boolean; readiness?: number | null }[]): number {
  const xs: number[] = [];
  for (let i = tage.length - 2; i >= 0 && xs.length < 28; i--) {
    const t = tage[i];
    if (t.krank || t.readiness == null) continue;
    xs.push(t.readiness);
  }
  return xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : NaN;
}

/** 29.11.2026: eigenständige Kachel für die Spalte „Morgen“ neben „Gestern“. */
export function MorgenTile() {
  const [d, setD] = useState<{ tage: VbTag[]; basis: number; erstellt?: string } | null | 'laden'>('laden');
  useEffect(() => {
    let ab = false;
    (async () => {
      try {
        const [t, it] = await Promise.all([ladeTage().catch(() => []), fetchExtras<any>('prognose', 1)]);
        const pg = it?.[0]?.data;
        if (!ab) setD(pg?.vorausblick?.tage ? { tage: pg.vorausblick.tage, basis: basisAus(t as any), erstellt: pg.erstellt } : null);
      } catch { if (!ab) setD(null); }
    })();
    return () => { ab = true; };
  }, []);
  if (d === 'laden') return <div className="panel-raised p-4"><p className="text-sm text-ink-dim">Ausblick lädt…</p></div>;
  const leer = <div className="panel-raised p-4"><p className="text-sm text-ink-dim">Für morgen liegt noch kein Vorausblick vom Mac vor.</p></div>;
  const m = new Date(); m.setDate(m.getDate() + 1);
  if (!d || !d.tage.some((t) => t.datum.slice(0, 10) === m.toLocaleDateString('sv-SE'))) return leer;
  return <MorgenVorschau tage={d.tage} basis={d.basis} erstellt={d.erstellt} />;
}
