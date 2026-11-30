/**
 * Coach Kira · Wochenplan – direkt von der KI (lokal coach-kira oder Cloud), ohne KI-Report im Sheet.
 * Kira plant 14 Tage, die Cockpit-Simulation prüft ACWR, Monotonie, Ruhetage und Fitness,
 * Verstöße gehen bis zu 3 Runden zurück an Kira. Ergebnis landet nur in der Simulation
 * (und wird im Browser gemerkt); gespeichert wird erst mit „In Timeline speichern“.
 */
import { useCallback, useEffect, useMemo, useState } from 'react';
import { useEngine } from '../lib/engine';
import { runPlanLoop, evaluate, localLlm, type LoopDay, type LoopSimRow } from '../lib/planLoop';
import { planChecks, type PlanRow } from '../screens/StrategyPanel';
import { fetchExtras } from '../lib/extras';
import { zielplanVorgabe } from '../lib/zielplan';
import { fmtDateShort, fmtNum } from '../lib/format';
import { WorkoutPanel } from './WorkoutPanel';
import { PlanProjektion } from './PlanProjektion';
import type { PlanDay } from '../lib/api';
import { ladeLangKontext } from '../lib/briefingLocal';
import { langeEinheitenBlock } from '../lib/kiraPrompts';
import { esGesamt, essSpanne, type LangKontext } from '../lib/esLang';
import { ladeP4 } from '../lib/paket4';
import { fetchGarminTage } from '../lib/garmin';
import { tourformFuerZiele, tourformText } from '../lib/tourformZiele';
import { wochenplanSenden, wochenplanAbgleich, EVT_WOCHENPLAN } from '../lib/geraeteSync';
import { ladeLastProfil, wochenKorridore, korridorText, type LastProfil, type WochenKorridor, type KorridorModus } from '../lib/lastKorridor';

const KEY = 'ck_kira_wochenplan_v1';

export type WochenplanTag = {
  date: string;
  day?: string;
  load: number;
  zone: string;
  sport: string;
  training: string;
  alt: string;
  why: string;
  locked: boolean;
  vorher: number;
  /** 21.11.2026: lange Einheit – Dauer (h) und erwarteter Einfluss auf den Endurance Score (Punkte) von Kira */
  langH?: number | null;
  esEffekt?: number | null;
};
export type Wochenplan = {
  erstellt: string;
  engine: 'local' | 'pplx';
  summary: string;
  violations: string[];
  runden: number;
  maxAcwr: number;
  finalCtl: number;
  tage: WochenplanTag[];
  /** 30.11.2026: Variante (normal/aggressiv); die aggressive hängt als alternative am normalen Plan */
  modus?: KorridorModus;
  alternative?: Wochenplan | null;
};

export function loadWochenplan(): Wochenplan | null {
  try {
    const j = JSON.parse(localStorage.getItem(KEY) || 'null');
    return j && Array.isArray(j.tage) ? (j as Wochenplan) : null;
  } catch {
    return null;
  }
}

const BASIS_SPORT = ['Bike', 'Run', 'Hike', 'Row', 'Strength', 'Off'];

export function KiraWochenplanTile({
  sim,
  loads,
  zones,
  sports,
  locks,
  simulateWith,
  recGap,
  onApply,
  onPlan,
  esStart,
  loadHistory,
}: {
  sim: PlanRow[];
  loads: number[];
  zones: string[];
  sports: string[];
  locks: boolean[];
  simulateWith: (l: number[], z: string[]) => PlanRow[];
  recGap: number;
  onApply: (loads: number[], zones: string[], sports: string[]) => void;
  onPlan?: (p: Wochenplan | null) => void;
  /** 30.11.2026: für die Projektion des Ausdauerwerts (letzter Garmin-Wert, Lasthistorie) */
  esStart?: { date: string; value: number } | null;
  loadHistory?: number[];
}) {
  const [engine] = useEngine();
  const [busy, setBusy] = useState(false);
  const [progress, setProgress] = useState('');
  const [err, setErr] = useState<string | null>(null);
  const [plan, setPlan] = useState<Wochenplan | null>(() => loadWochenplan());
  const [wahl, setWahl] = useState<KorridorModus>('normal');
  const [openDate, setOpenDate] = useState<string | null>(null);
  const [extraCtx, setExtraCtx] = useState('');
  const [langK, setLangK] = useState<LangKontext | null>(null);
  // 30.11.2026: persönlicher Wochenlast-Korridor (Historie statt „Fitness halten“)
  const [lp, setLp] = useState<{ profil: LastProfil | null; istWoche: Record<string, number> } | null>(null);
  useEffect(() => {
    let off = false;
    ladeLastProfil().then(({ profil, tage }) => {
      if (off) return;
      const ist: Record<string, number> = {};
      const h = new Date().toLocaleDateString('sv-SE');
      for (const t of tage) if (t.date < h) ist[t.date] = t.load || 0;
      setLp({ profil, istWoche: ist });
    });
    return () => { off = true; };
  }, []);

  // Wochenplan auf allen Geräten gleich: beim Öffnen abgleichen, Plan eines anderen Geräts übernehmen
  useEffect(() => {
    const neu = () => setPlan(loadWochenplan());
    window.addEventListener(EVT_WOCHENPLAN, neu);
    wochenplanAbgleich().catch(() => {});
    return () => window.removeEventListener(EVT_WOCHENPLAN, neu);
  }, []);

  // Nur Pläne zeigen, die zum aktuellen 14-Tage-Fenster passen
  const fenster = sim.map((r) => r.date);
  const angezeigt = wahl === 'aggressiv' && plan?.alternative ? plan.alternative : plan;
  const gueltig = angezeigt && angezeigt.tage.some((t) => fenster.includes(t.date)) ? angezeigt : null;
  useEffect(() => {
    onPlan?.(gueltig);
  }, [gueltig?.erstellt]); // eslint-disable-line react-hooks/exhaustive-deps

  // Lange Einheiten (Vorgabe aus dem Endurance-Score-Hebel, Stand und Termine) – vor jedem Planen frisch
  useEffect(() => {
    let off = false;
    ladeLangKontext().then((k) => { if (!off) setLangK(k); }).catch(() => {});
    return () => { off = true; };
  }, [fenster[0]]); // eslint-disable-line react-hooks/exhaustive-deps

  // Zusatzwissen aus den Extras (nur lesen): Vorausblick, Saisonrahmen, Ziele
  useEffect(() => {
    let off = false;
    fetchExtras(['prognose', 'saison', 'ziel'], 20)
      .then((items) => {
        if (off) return;
        const first = (t: string) => items.find((x) => x.typ === t);
        const z: string[] = [];
        const pg = first('prognose')?.data as any;
        if (pg) {
          const v = pg.vorausblick || {};
          if (pg.fruehwarnung) z.push(`FRÜHWARNUNG: ${pg.fruehwarnung.stufe} – ${pg.fruehwarnung.prognose || ''}`);
          if (v.halte_woche) z.push(`FITNESS HALTEN: auf Dauer ${v.halte_woche} ESS/Woche (${v.halte_tag} ESS/Tag).`);
          if (Array.isArray(v.wochen) && v.wochen.length)
            z.push('VORAUSBLICK WOCHEN: ' + v.wochen.map((w: any) => `${w.von}–${w.bis} ${w.quelle} ${w.last} ESS (${w.diff >= 0 ? '+' : ''}${w.diff} zu Fitness halten)`).join('; '));
          if (v.qualitaetstag?.tag) z.push(`BESTER QUALITÄTSTAG laut Vorausblick: ${v.qualitaetstag.tag}.`);
          const gl = pg.garmin_lage;
          if (gl && typeof gl === 'object')
            z.push(
              `GARMIN-LAGE: Body Battery Aufwachen ${gl.bb_aufwachen ?? '-'} (Schnitt ${gl.bb_schnitt ?? '-'}), Schlafbedarf ${gl.schlafbedarf_diff_min ?? '-'} min, letzte 7 Tage ${gl.std7 ?? '-'} h / ${gl.km7 ?? '-'} km / ${gl.hm7 ?? '-'} hm, Zonen Z1–Z5 ${(gl.zonen7_pct || []).join('/')} %.`,
            );
        }
        const sa = first('saison')?.data as any;
        if (sa?.wochen?.length) {
          const von = fenster[0] || '';
          const bis = fenster[fenster.length - 1] || '';
          const ws = sa.wochen.filter((w: any) => w.start && w.start <= bis && addDays(w.start, 6) >= von);
          if (ws.length) z.push('SAISONRAHMEN: ' + ws.map((w: any) => `KW ${w.kw} ab ${w.start}: ${w.phase}, Ziel ${w.ziel_ess} ESS, Sportmix ${w.sportmix || '-'}, Fokus ${w.fokus || '-'}`).join(' | '));
        }
        const ziele = items.filter((x) => x.typ === 'ziel').map((x) => (x.data as any)?.ziel).filter(Boolean);
        if (ziele.length) z.push('ZIELE: ' + ziele.map((g: any) => `${g.name} am ${g.datum} (Prio ${g.prioritaet})`).join('; '));
        // Zielpläne (Ziele & Touren › Zielplan Tag für Tag): Vorgaben für die nächsten 14 Tage
        const hz = new Date().toLocaleDateString('sv-SE');
        for (const x of items.filter((y) => y.typ === 'ziel' && y.datum >= hz).sort((a, b) => (a.datum < b.datum ? -1 : 1))) {
          const v = zielplanVorgabe((x.data as any)?.zielplan, hz, 14);
          if (v) z.push(v);
        }
        setExtraCtx(z.join('\n'));
        // Tourform je kommender Zieltour (gleiche Rechnung wie die Kachel Tourform)
        const heuteIso = new Date().toLocaleDateString('sv-SE');
        const kommend = ziele.filter((g: any) => g.datum && g.datum >= heuteIso).sort((a: any, b: any) => (a.datum < b.datum ? -1 : 1));
        if (kommend.length)
          Promise.all([ladeP4(), fetchGarminTage()])
            .then(([p4, g]) => {
              if (off) return;
              const tf = tourformText(tourformFuerZiele(p4, kommend, g));
              if (tf) setExtraCtx(z.concat(tf).join('\n'));
            })
            .catch(() => {});
      })
      .catch(() => setExtraCtx(''));
    return () => {
      off = true;
    };
  }, [fenster[0]]); // eslint-disable-line react-hooks/exhaustive-deps

  const days: LoopDay[] = useMemo(
    () => sim.map((r, i) => ({ date: r.date, day: r.day, load: loads[i] ?? r.sim_load, zone: zones[i] ?? r.zone, sport: sports[i] ?? r.sport, locked: !!locks[i] })),
    [sim, loads, zones, sports, locks],
  );
  const korridore: WochenKorridor[] = useMemo(() => {
    if (!lp?.profil || !sim.length) return [];
    const mo = monday(sim[0].date);
    const vorTage: number[] = [];
    for (let d = mo; d < sim[0].date; d = addDays(d, 1)) vorTage.push(lp.istWoche[d] ?? 0);
    return wochenKorridore(lp.profil, 3, sim[0].date, vorTage, 'normal');
  }, [lp, sim]);
  const korridoreAggr: WochenKorridor[] = useMemo(() => {
    if (!lp?.profil || !sim.length) return [];
    const mo = monday(sim[0].date);
    const vorTage: number[] = [];
    for (let d = mo; d < sim[0].date; d = addDays(d, 1)) vorTage.push(lp.istWoche[d] ?? 0);
    return wochenKorridore(lp.profil, 3, sim[0].date, vorTage, 'aggressiv');
  }, [lp, sim]);
  /** Ist-Last der Wochentage vor dem Planfenster (Mo bis gestern) */
  const vorLast = useMemo(() => {
    if (!lp || !sim.length) return 0;
    let x = 0;
    for (let d = monday(sim[0].date); d < sim[0].date; d = addDays(d, 1)) x += lp.istWoche[d] ?? 0;
    return x;
  }, [lp, sim]);
  // 30.11.2026: Kira nutzt die vorgegebenen Sportarten aus dem Plan (Sport je Tag bleibt, Off-Tage nur mit diesen Sportarten)
  const vorgabeSportarten = useMemo(() => Array.from(new Set(sports.filter((x) => x && !/^(off|rest|ruhe|-)$/i.test(x.trim())))), [sports]);
  const sportsAllowed = useMemo(
    () => (vorgabeSportarten.length ? [...vorgabeSportarten, 'Off'] : Array.from(new Set([...BASIS_SPORT, ...sports.filter(Boolean)]))),
    [sports, vorgabeSportarten],
  );
  const simulate = useCallback((l: number[], z: string[]) => simulateWith(l, z) as unknown as LoopSimRow[], [simulateWith]);
  const checkFuer = useCallback(
    (korridore: WochenKorridor[]) => (rows: LoopSimRow[]) => {
      const out = planChecks(rows as unknown as PlanRow[], recGap).map((c) => ({ ...c, cap: c.cap === 'QUALITY' ? undefined : c.cap }));
      // 30.11.2026: Wochensumme gegen den persönlichen Korridor (nur volle Kalenderwochen im Fenster)
      const pr = rows as unknown as PlanRow[];
      for (const k of korridore) {
        const idx = pr.map((r, i) => (monday(r.date) === k.start ? i : -1)).filter((i) => i >= 0);
        if (!idx.length) continue;
        const vor = k.start === monday(pr[0].date) ? vorLast : 0;
        const tageAbgedeckt = idx.length + (k.start === monday(pr[0].date) ? Math.round((new Date(pr[0].date + 'T12:00:00').getTime() - new Date(k.start + 'T12:00:00').getTime()) / 86400000) : 0);
        if (tageAbgedeckt < 7) continue;
        const sum = vor + idx.reduce((a, i) => a + (Number(pr[i].sim_load) || 0), 0);
        const last = out[idx[idx.length - 1]];
        if (sum > k.max * 1.05) last.issues.push(`Woche ab ${fmtDateShort(k.start)}: ${Math.round(sum)} ESS über deinem Korridor ${k.min}–${k.max} (${k.art})`);
        else if (sum < k.min * 0.9 && k.art !== 'Entlastung') last.issues.push(`Woche ab ${fmtDateShort(k.start)}: ${Math.round(sum)} ESS unter deinem Korridor ${k.min}–${k.max} – deine Historie verträgt mehr`);
        if (last.issues.length && last.level === 'ok') last.level = 'warn';
      }
      return out;
    },
    [recGap, vorLast],
  );
  const check = useMemo(() => checkFuer(korridore), [checkFuer, korridore]);
  const checkAggr = useMemo(() => checkFuer(korridoreAggr), [checkFuer, korridoreAggr]);
  const checkAngezeigt = wahl === 'aggressiv' && plan?.alternative ? checkAggr : check;

  const run = useCallback(async (nur?: KorridorModus) => {
    setBusy(true);
    setErr(null);
    try {
      const s = sim[0];
      const lk = (await ladeLangKontext().catch(() => null)) || langK; // Vorgabe evtl. gerade geändert
      if (lk) setLangK(lk);
      const langTxt = lk ? langeEinheitenBlock(lk, 'wochenplan').trim() + '\n' : '';
      // 30.11.2026: zwei Varianten – normal (+10–20 %) und aggressiv (+25–35 %), beide mit Kiras Prüfschleife
      const plane = async (modus: KorridorModus): Promise<Wochenplan> => {
        const ks = modus === 'aggressiv' ? korridoreAggr : korridore;
        const context =
          `STAND HEUTE (${s?.date || ''}): ATL ${fmtNum(s?.atl)}, CTL ${fmtNum(s?.ctl)}, ACWR ${fmtNum(s?.acwr, 2)}, Monotonie ${fmtNum(s?.monotony, 2)}.\n` +
          (extraCtx ? extraCtx + '\n' : '') +
          langTxt +
          (lp?.profil && ks.length ? korridorText(lp.profil, ks, modus) + (vorLast > 0 ? ` In der laufenden Woche sind schon ${Math.round(vorLast)} ESS absolviert (zählen zur Wochensumme).` : '') + '\n' : '') +
          'AUFGABE: Plane die 14 Tage als Wochenplan – passend zu Saisonrahmen, Zielen, Tourform, langen Einheiten und Garmin-Lage. ' +
          (ks.length
            ? 'Wochenlast im persönlichen Korridor (Vorrang vor „Fitness halten“ und vor einem niedrigeren Saison-Ziel); „Fitness halten“ ist nur die Untergrenze. Entlastung nur, wenn der Korridor sie vorsieht oder die Morgenlage es verlangt. '
            : 'Wochenlast möglichst nah an Fitness halten bzw. Saison-Ziel, Entlastung wo der Körper es braucht. ') +
          (modus === 'aggressiv' ? 'Aggressiv heißt: mehr Volumen und ein zusätzlicher fordernder Reiz pro Woche, ACWR-, Monotonie- und Ruhetagsregeln gelten trotzdem. ' : '') +
          (vorgabeSportarten.length ? `Sportart je Tag ist vorgegeben (Spalte Sport) – nicht ändern; an Off-Tagen nur: ${vorgabeSportarten.join(', ')}.` : 'Sport je Tag aus der erlaubten Liste.');
        const label = modus === 'aggressiv' ? 'Aggressiv' : 'Normal';
        const r = await runPlanLoop({
          days,
          simulate,
          check: modus === 'aggressiv' ? checkAggr : check,
          context,
          sportsAllowed,
          sportFest: vorgabeSportarten.length > 0,
          korridor: ks.length > 0,
          llm: localLlm,
          onProgress: (m) => setProgress(`${label} · ${m}`),
          langTermine: (lk?.termine || []).map((t) => ({ date: t.date, art: t.art })),
        });
        const b = r.best;
        return {
          erstellt: new Date().toISOString(),
          engine,
          modus,
          summary: b.summary,
          violations: b.violations,
          runden: r.rounds.length,
          maxAcwr: b.maxAcwr,
          finalCtl: b.finalCtl,
          tage: days.map((d, i) => ({
            date: d.date,
            day: d.day,
            load: b.loads[i],
            zone: b.zones[i],
            sport: b.sports?.[i] || d.sport,
            training: b.training?.[i] || '',
            alt: b.alt?.[i] || '',
            why: b.why[i] || '',
            locked: d.locked || i === 0,
            vorher: d.load,
            langH: b.langH?.[i] ?? null,
            esEffekt: b.esEffekt?.[i] ?? null,
          })),
        };
      };
      let neu: Wochenplan;
      if (nur === 'aggressiv' && plan && plan.tage.some((t) => t.date === days[1]?.date)) {
        // nur die aggressive Variante zum bestehenden Plan ergänzen
        const aggr = await plane('aggressiv');
        neu = { ...plan, modus: 'normal', alternative: aggr, erstellt: new Date().toISOString() };
        setWahl('aggressiv');
      } else {
        const normal = await plane('normal');
        let aggr: Wochenplan | null = null;
        if (korridoreAggr.length) {
          try { aggr = await plane('aggressiv'); } catch (e) { setErr('Aggressive Variante: ' + (e instanceof Error ? e.message : String(e))); }
        }
        neu = { ...normal, alternative: aggr, erstellt: new Date().toISOString() };
        setWahl('normal');
      }
      setPlan(neu);
      try {
        localStorage.setItem(KEY, JSON.stringify(neu));
      } catch {
        /* egal */
      }
      wochenplanSenden(neu).catch(() => {}); // auf alle Geräte
    } catch (e) {
      setErr(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(false);
      setProgress('');
    }
  }, [sim, days, simulate, check, checkAggr, sportsAllowed, vorgabeSportarten, engine, extraCtx, langK, lp, korridore, korridoreAggr, vorLast, plan]);

  const apply = () => {
    if (!gueltig) return;
    const by = new Map(gueltig.tage.map((t) => [t.date, t]));
    const pick = <T,>(cur: T[], f: (t: WochenplanTag) => T) => cur.map((v, i) => {
      const t = by.get(days[i]?.date);
      return !t || locks[i] || i === 0 ? v : f(t);
    });
    onApply(pick(loads, (t) => t.load), pick(zones, (t) => t.zone), pick(sports, (t) => t.sport));
  };

  // Prüfung gegen den aktuellen Stand (falls Tage inzwischen gesperrt/geändert wurden)
  const pruef = useMemo(() => {
    if (!gueltig) return null;
    const by = new Map(gueltig.tage.map((t) => [t.date, t]));
    const l = days.map((d, i) => (d.locked || i === 0 ? d.load : by.get(d.date)?.load ?? d.load));
    const z = days.map((d, i) => (d.locked || i === 0 ? d.zone : by.get(d.date)?.zone ?? d.zone));
    return { ...evaluate(days, l, z, simulate, checkAngezeigt), loads: l };
  }, [gueltig, days, simulate, checkAngezeigt]);

  const wochen = useMemo(() => {
    if (!gueltig) return [] as { von: string; summe: number }[];
    const out: { von: string; summe: number }[] = [];
    gueltig.tage.forEach((t) => {
      const mo = monday(t.date);
      const w = out.find((x) => x.von === mo);
      if (w) w.summe += t.load;
      else out.push({ von: mo, summe: t.load });
    });
    return out;
  }, [gueltig]);

  // Termine aus der Vorgabe (Endurance-Score-Hebel): Datum → Richtwert
  const langTermin = useMemo(
    () => new Map((langK?.termine || []).map((t) => [t.date, `Richtwert ${fmtH(t.dauerH)}${t.art === 'sehr_lang' ? ' (sehr lang)' : ''}`])),
    [langK],
  );
  // Lange Einheit einen Tag neben dem Termin: als Verschiebung anzeigen
  const wtDatum = (d: string) => `${['So', 'Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa'][new Date(d + 'T12:00:00').getDay()]} ${d.slice(8, 10)}.${d.slice(5, 7)}.`;
  const nachbar = (d: string, n: number) => { const x = new Date(d + 'T12:00:00'); x.setDate(x.getDate() + n); return x.toLocaleDateString('sv-SE'); };
  const langAm = (d: string) => !!gueltig?.tage.find((x) => x.date === d && x.langH != null);
  const verschobenAuf = (termin: string): string | null => {
    if (langAm(termin)) return null;
    for (const n of [-1, 1]) { const d = nachbar(termin, n); if (langAm(d) && !langTermin.has(d)) return wtDatum(d); }
    return null;
  };
  const verschobenVon = (d: string): string | null => {
    if (langTermin.has(d)) return null;
    for (const n of [1, -1]) { const t = nachbar(d, n); if (langTermin.has(t) && !langAm(t)) return wtDatum(t); }
    return null;
  };
  // Eigene Rechnung statt Kiras Schätzung: Endurance = Dauer-Zuschlag + Lastwirkung; ESS gegen die übliche Spanne prüfen
  const langCheck = (t: WochenplanTag): { es: number | null; hinweis: string | null } | null => {
    if (t.langH == null || !langK) return null;
    const es = esGesamt(t.load, t.langH, langK.effekt).gesamt;
    const sp = essSpanne(t.langH, t.sport, langK.essProStunde);
    const teile: string[] = [];
    if (sp && (t.load < sp.von * 0.85 || t.load > sp.bis * 1.15)) teile.push(`ESS für ${fmtH(t.langH)} ${t.sport} sonst ${sp.von}–${sp.bis}`);
    if (t.esEffekt != null && Math.abs(t.esEffekt - es) > 10) teile.push(`Kira schätzte Endurance ${vzS(t.esEffekt)}, gerechnet ${vzS(es)}`);
    return { es, hinweis: teile.length ? teile.join(' · ') : null };
  };
  const openTag = gueltig?.tage.find((t) => t.date === openDate) || null;
  const openDay: PlanDay | null = openTag
    ? { date: openTag.date, day: openTag.day, recommended_load_ess: openTag.load, original_load_ess: openTag.vorher, recommended_zone: openTag.zone, training_1: `${openTag.sport}${openTag.training ? ' – ' + openTag.training : ''}`, training_2: openTag.alt, projected_effect: openTag.why }
    : null;
  const engLabel = engine === 'pplx' ? 'Cloud' : 'lokal (coach-kira)';

  return (
    <div className="panel-raised p-4 border-accent-strong/20">
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div>
          <div className="label">Coach Kira · Wochenplan</div>
          <p className="text-2xs text-ink-dim mt-1">
            Direkt von Kira · {gueltig ? `${gueltig.engine === 'pplx' ? 'Cloud' : 'lokal'} · ${new Date(gueltig.erstellt).toLocaleString('de-DE', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' })} Uhr · ${gueltig.runden} Runde${gueltig.runden === 1 ? '' : 'n'}` : 'noch kein Plan'}
            {busy && progress ? ' · ' + progress : ''}
          </p>
          {korridore.length > 0 && lp?.profil && (
            <p className="text-2xs text-ink-muted mt-1 tnum" data-testid="lastkorridor" title={korridore.map((k) => `${fmtDateShort(k.start)}: ${k.grund}`).join('\n')}>
              Dein Korridor normal: {korridore.slice(0, 2).map((k) => `ab ${fmtDateShort(k.start)} ${k.min}–${k.max}`).join(' · ')} ESS
              {korridoreAggr.length > 0 && <> · aggressiv: {korridoreAggr.slice(0, 2).map((k) => `ab ${fmtDateShort(k.start)} ${k.min}–${k.max}`).join(' · ')} ESS</>}
              {' '}· aus {lp.profil.wochen} gesunden Wochen (Median {lp.profil.median}, p90 {lp.profil.p90})
            </p>
          )}
        </div>
        <div className="flex flex-wrap gap-2">
          {gueltig && (
            <button className="btn btn-ghost text-xs px-2 py-1" onClick={apply} disabled={busy}>
              In Simulation übernehmen
            </button>
          )}
          <button className="btn btn-primary text-xs px-2 py-1" onClick={() => run()} disabled={busy || !sim.length}>
            {busy ? 'Kira plant…' : `${gueltig ? 'Neu planen' : 'Plan erstellen'} · ${engLabel}`}
          </button>
        </div>
      </div>

      {err && <p className="mt-3 rounded border border-ampel-rot/40 bg-ampel-rot/10 px-3 py-2 text-xs text-red-400">{err}</p>}

      {!gueltig && !busy && !err && (
        <p className="mt-3 text-sm text-ink-muted">
          Kira plant die nächsten 14 Tage direkt – mit Fitness, Garmin-Lage, Saisonrahmen, Zielen, langen Einheiten (Vorgabe im Endurance-Score-Hebel) und gesperrten Tagen. Die Simulation prüft jeden Vorschlag
          und schickt Regelverstöße bis zu dreimal zurück. Kira plant zwei Varianten (normal und aggressiv); lokal dauert das etwa 2–6 Minuten.
        </p>
      )}

      {(plan || korridoreAggr.length > 0) && (
        <div className="mt-3 inline-flex flex-wrap rounded-md border border-border p-0.5 text-xs" role="tablist" data-testid="plan-varianten">
          {(['normal', 'aggressiv'] as KorridorModus[]).map((m) => {
            const v = m === 'aggressiv' ? plan?.alternative ?? null : plan;
            if (!v) {
              return (
                <button key={m} role="tab" aria-selected={false} disabled={busy || !sim.length}
                  onClick={() => run(m === 'aggressiv' && plan ? 'aggressiv' : undefined)}
                  className="rounded px-3 py-1 text-ink-muted hover:text-ink">
                  {m === 'aggressiv' ? 'Aggressiv' : 'Normal'} · {busy ? 'Kira plant…' : 'jetzt planen'}
                </button>
              );
            }
            const summe = v.tage.reduce((a, t) => a + (t.load || 0), 0);
            return (
              <button
                key={m}
                role="tab"
                aria-selected={wahl === m}
                onClick={() => setWahl(m)}
                className={`rounded px-3 py-1 tnum ${wahl === m ? (m === 'aggressiv' ? 'bg-orange-500/20 text-orange-200' : 'bg-accent/20 text-ink') : 'text-ink-muted'}`}
              >
                {m === 'aggressiv' ? 'Aggressiv' : 'Normal'} · {fmtNum(summe)} ESS / 14 T · CTL {fmtNum(v.finalCtl)}
              </button>
            );
          })}
        </div>
      )}
      {gueltig?.modus === 'aggressiv' && (
        <p className="mt-2 text-2xs text-orange-300">
          Aggressiv: +25–35 % zum 4-Wochen-Schnitt. In deiner Historie lag die Bereitschaft nach solchen Wochen im Schnitt bei 53 statt 66, krank wurdest du danach nicht. Nach drei schweren Wochen bleibt die Entlastung Pflicht.
        </p>
      )}
      {gueltig && (
        <>
          {gueltig.summary && <p className="mt-3 text-sm leading-relaxed">{gueltig.summary}</p>}
          <div className="mt-2 flex flex-wrap gap-2 text-2xs">
            {pruef && (
              <span className={`chip border ${pruef.violations.length ? 'border-orange-400/50 text-orange-500' : 'border-green-500/50 text-green-600'}`}>
                {pruef.violations.length ? `${pruef.violations.length} Regelhinweis${pruef.violations.length === 1 ? '' : 'e'}` : 'Regeln erfüllt'}
              </span>
            )}
            {pruef && <span className="chip border border-border text-ink-muted">ACWR max {fmtNum(pruef.maxAcwr, 2)}</span>}
            {pruef && <span className="chip border border-border text-ink-muted">CTL Tag 14: {fmtNum(pruef.finalCtl)}</span>}
            {pruef && <span className="chip border border-border text-ink-muted">{pruef.restDays} Ruhetage</span>}
            {wochen.map((w) => (
              <span key={w.von} className="chip border border-border text-ink-muted">
                Woche ab {fmtDateShort(w.von)}: {fmtNum(w.summe + (w.von === monday(sim[0]?.date || '') ? vorLast : 0))} ESS
                {(() => { const k = (gueltig?.modus === 'aggressiv' ? korridoreAggr : korridore).find((x) => x.start === w.von); return k ? ` · Korridor ${k.min}–${k.max}` : ''; })()}
              </span>
            ))}
          </div>
          {pruef && pruef.rows.length === sim.length && (
            <PlanProjektion
              kira={pruef.rows.map((r, i) => ({ date: days[i].date, ctl: r.ctl, load: pruef.loads[i] }))}
              aktuell={sim.map((r) => ({ date: r.date, ctl: r.ctl, load: Number(r.sim_load) || 0 }))}
              esStart={esStart ?? null}
              loadHistory={loadHistory || []}
            />
          )}
          {pruef && pruef.violations.length > 0 && (
            <ul className="mt-2 list-disc pl-5 text-2xs text-orange-500">
              {pruef.violations.slice(0, 5).map((v, i) => (
                <li key={i}>{v}</li>
              ))}
            </ul>
          )}
          <div className="mt-4 grid gap-2 md:grid-cols-2 xl:grid-cols-4">
            {gueltig.tage.map((t) => {
              const diff = t.load - t.vorher;
              return (
                <div key={t.date} className="rounded border border-border bg-bg-subtle/50 p-3 flex flex-col gap-1">
                  <div className="flex items-center justify-between">
                    <span className="tnum text-xs text-ink">
                      {t.day} {fmtDateShort(t.date)}
                    </span>
                    {t.locked && <span className="chip border border-border-strong text-2xs text-ink-muted">fest</span>}
                  </div>
                  <div className="tnum">
                    <span className="text-lg font-semibold text-accent">{fmtNum(t.load)} ESS</span>{' '}
                    <span className="text-2xs text-ink-dim">Plan {fmtNum(t.vorher)}</span>
                    {diff !== 0 && <span className={`text-2xs ${diff < 0 ? 'text-green-600' : 'text-orange-500'}`}> ({diff > 0 ? '+' : ''}{fmtNum(diff)})</span>}
                  </div>
                  <div className="text-2xs text-ink-muted">
                    {t.sport} · {t.zone || 'Zone offen'}
                  </div>
                  {(t.langH != null || langTermin.has(t.date)) && (
                    <div className={`text-2xs rounded px-1.5 py-0.5 self-start border ${t.langH != null ? 'border-accent-strong/50 text-accent' : 'border-orange-400/60 text-orange-500'}`}>
                      {t.langH != null
                        ? `Lange Einheit ${fmtH(t.langH)}${verschobenVon(t.date) ? ` (statt ${verschobenVon(t.date)})` : ''}${langCheck(t)?.es != null ? ` · Endurance ${vzS(langCheck(t)!.es as number)}` : t.esEffekt != null ? ` · Endurance ${vzS(t.esEffekt)}` : ''}`
                        : verschobenAuf(t.date)
                          ? `Langer Tag laut Vorgabe – von Kira auf ${verschobenAuf(t.date)} verschoben`
                          : `Langer Tag laut Vorgabe – ${langTermin.get(t.date)}, von Kira nicht eingeplant`}
                    </div>
                  )}
                  {t.langH != null && langCheck(t)?.hinweis && <div className="text-2xs text-orange-500 leading-snug">{langCheck(t)!.hinweis}</div>}
                  {t.training && <div className="text-xs text-ink">{t.training}</div>}
                  {t.alt && <div className="text-2xs text-ink-dim">Alternative: {t.alt}</div>}
                  {t.why && <p className="text-2xs text-ink-muted leading-snug">{t.why}</p>}
                  {t.load > 0 && (
                    <button className="mt-1 text-2xs text-accent hover:underline self-start" onClick={() => setOpenDate(openDate === t.date ? null : t.date)}>
                      {openDate === t.date ? 'Workout schließen' : 'Workout'}
                    </button>
                  )}
                </div>
              );
            })}
          </div>
          {openDay && <WorkoutPanel key={openDay.date} day={openDay} onClose={() => setOpenDate(null)} />}
          <p className="mt-3 text-2xs text-ink-dim">
            „In Simulation übernehmen“ setzt Last, Zone und Sport der freien Tage; heute und gesperrte Tage bleiben. Der Plan gilt auf allen Geräten (Server), in die Timeline
            kommt er erst mit „In Timeline speichern“. Cloud nutzt pro Runde eine Chat-Anfrage.
          </p>
        </>
      )}
    </div>
  );
}

function vzS(x: number) {
  return `${x >= 0 ? '+' : '−'}${Math.abs(Math.round(x))}`;
}
function fmtH(h: number) {
  const m = Math.round(h * 60);
  return `${Math.floor(m / 60)}:${String(m % 60).padStart(2, '0')} h`;
}
function addDays(iso: string, n: number) {
  const d = new Date(iso + 'T12:00:00');
  d.setDate(d.getDate() + n);
  return d.toLocaleDateString('sv-SE');
}
function monday(iso: string) {
  const d = new Date(iso + 'T12:00:00');
  const wd = (d.getDay() + 6) % 7;
  d.setDate(d.getDate() - wd);
  return d.toLocaleDateString('sv-SE');
}
