/**
 * 30.11.2026: Persönlicher Wochenlast-Korridor aus Marcs eigener Historie (timeline ist die Wahrheit).
 *
 * Befund aus 66 Wochen (08/2025–11/2026, ohne Krankheit):
 *  - 750–1050 ESS/Woche: Bereitschaft in der Folgewoche stabil (Ø 65–66). Median gesunder Wochen 783, p75 904, p90 1038.
 *  - Entscheidend ist die Steigerung zum Ø der 4 Wochen davor: bis +10 % steigt die Bereitschaft (+5),
 *    +10–25 % leicht fallend, ab +25 % deutlich niedriger (Ø 53), ab +40 % −14 Punkte.
 *  - Zwei von drei Krankheitsphasen kamen nach drei Wochen um 1000 ESS ohne Entlastung → nach drei schweren Wochen (≥ 95 % p75) entlasten.
 *
 * Regel: Wochenlast = Ø der letzten 4 Wochen × 1,10–1,20, Obergrenze eigene Spitzenwochen (p90),
 * nach drei Aufbauwochen eine Entlastungswoche (65–75 %). „Fitness halten“ ist nur noch die Untergrenze-Info.
 */
import { ladeTage, type ETag } from './recoveryPrice';

export const RAMPE_MIN = 1.1;
export const RAMPE_MAX = 1.2;
/** 30.11.2026: aggressive Variante – +25–35 %. Historie: 7 solche Wochen, Bereitschaft danach Ø 53 statt 66, keine Krankheit binnen 14 Tagen. */
export const RAMPE_AGGR: [number, number] = [1.25, 1.35];
export type KorridorModus = 'normal' | 'aggressiv';
export const ENTLASTUNG = [0.65, 0.75] as const;
export const AUFBAU_FOLGE_MAX = 3;

export interface LastProfil {
  median: number;
  p75: number;
  p90: number;
  max: number;
  wochen: number;
  /** Ø Wochenlast der letzten 28 Tage vor heute */
  avg4: number;
  /** aufeinanderfolgende schwere Wochen bis zur letzten vollen Woche */
  aufbauFolge: number;
  /** Summen der letzten 4 vollen Kalenderwochen (älteste zuerst) */
  letzte4: number[];
}

export interface WochenKorridor {
  start: string; // Montag
  min: number;
  max: number;
  art: 'Aufbau' | 'Halten' | 'Entlastung';
  avg4: number;
  grund: string;
}

const iso = (d: Date) => d.toLocaleDateString('sv-SE');
const r10 = (x: number) => Math.round(x / 10) * 10;
const krank = (t: ETag) => t.krank || /krank/i.test(t.sport || '');
function montag(dIso: string) {
  const d = new Date(dIso + 'T12:00:00');
  d.setDate(d.getDate() - ((d.getDay() + 6) % 7));
  return iso(d);
}
function plus(dIso: string, n: number) {
  const d = new Date(dIso + 'T12:00:00');
  d.setDate(d.getDate() + n);
  return iso(d);
}
function quantil(xs: number[], q: number) {
  const s = [...xs].sort((a, b) => a - b);
  if (!s.length) return 0;
  const p = (s.length - 1) * q, lo = Math.floor(p), hi = Math.ceil(p);
  return s[lo] + (s[hi] - s[lo]) * (p - lo);
}

/** Profil aus Tageswerten (bis gestern). */
export function lastProfil(tage: ETag[], heute = iso(new Date())): LastProfil | null {
  const vorher = tage.filter((t) => t.date < heute);
  if (vorher.length < 56) return null;
  const by = new Map(vorher.map((t) => [t.date, t]));
  // volle Kalenderwochen
  const wochen: { start: string; sum: number; krank: boolean }[] = [];
  let m = montag(vorher[0].date);
  if (m < vorher[0].date) m = plus(m, 7);
  while (plus(m, 6) < heute) {
    let sum = 0, k = false, n = 0;
    for (let i = 0; i < 7; i++) {
      const t = by.get(plus(m, i));
      if (!t) continue;
      n++;
      sum += t.load || 0;
      if (krank(t)) k = true;
    }
    if (n >= 6) wochen.push({ start: m, sum, krank: k });
    m = plus(m, 7);
  }
  const gesund = wochen.filter((w) => !w.krank && w.sum >= 300).map((w) => w.sum);
  if (gesund.length < 8) return null;
  const last28 = vorher.slice(-28);
  const avg4 = (last28.reduce((a, t) => a + (t.load || 0), 0) / Math.max(1, last28.length)) * 7;
  // Schwere Aufbauwochen rückwärts zählen: Woche ≥ 95 % deines p75 (die Krankheitsphasen kamen nach solchen Blöcken).
  // Wiedereinstieg nach Reise/Krankheit auf normalem Niveau zählt nicht als Block.
  const p75 = quantil(gesund, 0.75);
  let folge = 0;
  for (let i = wochen.length - 1; i >= 0; i--) {
    const w = wochen[i];
    if (!w.krank && w.sum >= 0.95 * p75) folge++;
    else break;
  }
  return {
    median: Math.round(quantil(gesund, 0.5)),
    p75: Math.round(p75),
    p90: Math.round(quantil(gesund, 0.9)),
    max: Math.round(Math.max(...gesund)),
    wochen: gesund.length,
    avg4: Math.round(avg4),
    aufbauFolge: folge,
    letzte4: wochen.slice(-4).map((w) => Math.round(w.sum)),
  };
}

/**
 * Korridore für die nächsten `n` Kalenderwochen ab der Woche von `heute`.
 * Für Folgewochen wird angenommen, dass die Vorwoche in der Mitte ihres Korridors lag.
 */
export function wochenKorridore(p: LastProfil, n = 3, heute = iso(new Date()), istDieseWoche?: number[], modus: KorridorModus = 'normal'): WochenKorridor[] {
  const out: WochenKorridor[] = [];
  const aggr = modus === 'aggressiv';
  const [rLo, rHi] = aggr ? RAMPE_AGGR : [RAMPE_MIN, RAMPE_MAX];
  // Obergrenze: normal = deine Spitzenwochen (p90), aggressiv = Mitte zwischen p90 und deiner größten gesunden Woche
  const deckel = aggr ? Math.round((p.p90 + p.max) / 2) : p.p90;
  // rollierende Wochenlasten (jüngste zuletzt) – Start: 4 × Ø der letzten 4 Wochen
  const hist = p.letzte4.length === 4 ? [...p.letzte4] : [p.avg4, p.avg4, p.avg4, p.avg4];
  let folge = p.aufbauFolge;
  let start = montag(heute);
  for (let k = 0; k < n; k++) {
    const avg4 = k === 0 ? p.avg4 : hist.slice(-4).reduce((a, b) => a + b, 0) / 4;
    let min: number, max: number, art: WochenKorridor['art'], grund: string;
    if (folge >= AUFBAU_FOLGE_MAX) {
      art = 'Entlastung';
      min = avg4 * ENTLASTUNG[0];
      max = avg4 * ENTLASTUNG[1];
      grund = `${folge} Aufbauwochen in Folge – Entlastung (deine Krankheitsphasen kamen nach drei Wochen um 1000 ESS ohne Pause)`;
      folge = 0;
    } else if (avg4 * rLo >= deckel) {
      art = 'Halten';
      min = Math.min(avg4, aggr ? p.p90 : p.p75);
      max = deckel;
      grund = `Ø 4 Wochen ${Math.round(avg4)} ESS liegt schon an deiner Obergrenze (${deckel})`;
      folge++;
    } else {
      art = 'Aufbau';
      min = Math.min(avg4 * rLo, aggr ? p.p90 : p.p75);
      max = Math.min(avg4 * rHi, deckel);
      grund = aggr
        ? `Ø 4 Wochen ${Math.round(avg4)} ESS × 1,25–1,35 – aggressiv: Bereitschaft danach bisher Ø 53 statt 66`
        : `Ø 4 Wochen ${Math.round(avg4)} ESS × 1,10–1,20 (ab +25 % fiel deine Bereitschaft bisher deutlich)`;
      if ((min + max) / 2 >= 0.95 * p.p75) folge++;
      else folge = 0;
    }
    if (max < min) max = min;
    out.push({ start, min: r10(min), max: r10(max), art, avg4: Math.round(avg4), grund });
    hist.push(k === 0 && istDieseWoche?.length ? Math.max((min + max) / 2, istDieseWoche.reduce((a, b) => a + b, 0)) : (min + max) / 2);
    start = plus(start, 7);
  }
  return out;
}

let cache: Promise<{ profil: LastProfil | null; tage: ETag[] }> | null = null;
export function ladeLastProfil() {
  if (!cache) cache = ladeTage().then((tage) => ({ profil: lastProfil(tage), tage })).catch(() => { cache = null; return { profil: null, tage: [] }; });
  return cache;
}

export function korridorText(p: LastProfil, ks: WochenKorridor[], modus: KorridorModus = 'normal'): string {
  return (
    (modus === 'aggressiv' ? 'AGGRESSIVE VARIANTE (Marc will mehr Reiz; in seiner Historie folgte auf +25–35 % eine Folgewoche mit Bereitschaft Ø 53 statt 66, aber keine Krankheit) – ' : '') +
    `PERSÖNLICHER LASTKORRIDOR (aus Marcs Historie, ${p.wochen} gesunde Wochen: Median ${p.median}, p75 ${p.p75}, p90 ${p.p90}, max ${p.max} ESS/Woche; ` +
    `bei 750–1050 ESS blieb seine Bereitschaft stabil, ab +25 % zum 4-Wochen-Schnitt fiel sie deutlich): ` +
    ks.map((k) => `Woche ab ${k.start}: ${k.art} ${k.min}–${k.max} ESS`).join('; ') +
    '. Diese Korridore sind die Wochenvorgabe – nicht konservativer planen, nur bei schlechter Morgenlage oder Frühwarnung rot darunter.'
  );
}
