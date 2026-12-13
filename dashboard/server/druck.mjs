/**
 * 13.12.2026: Druckansicht für die Apps (Mac/iPhone).
 * Die WKWebView-Hüllen können kein leeres Druckfenster öffnen (macOS-Fehler -50). Das Cockpit legt den fertigen
 * Bericht deshalb hier kurz ab und öffnet den Link im Standardbrowser, der den Druckdialog („Als PDF sichern“) zeigt.
 *   POST /api/druck        (Sitzung, text/html) → { ok, id }
 *   GET  /api/druck/:id    → HTML (zufällige 128-bit-ID, 15 Minuten gültig, nur im Speicher)
 */
import crypto from 'node:crypto';
import express from 'express';

const GUELTIG_MS = 15 * 60 * 1000;
const MAX = 20;

export function setupDruck(app, { aktiv = true } = {}) {
  const ablage = new Map();
  const aufraeumen = () => {
    const jetzt = Date.now();
    for (const [id, x] of ablage) if (x.bis < jetzt) ablage.delete(id);
    while (ablage.size > MAX) ablage.delete(ablage.keys().next().value);
  };
  if (!aktiv) return;
  app.post('/api/druck', express.text({ type: '*/*', limit: '8mb' }), (req, res) => {
    const html = typeof req.body === 'string' ? req.body : '';
    if (!html.startsWith('<!doctype html>') || html.length < 50) return res.status(400).json({ ok: false, error: 'Kein Bericht.' });
    aufraeumen();
    const id = crypto.randomBytes(16).toString('hex');
    ablage.set(id, { html, bis: Date.now() + GUELTIG_MS });
    res.json({ ok: true, id, gueltigMin: GUELTIG_MS / 60000 });
  });
  app.get('/api/druck/:id', (req, res) => {
    aufraeumen();
    const x = /^[0-9a-f]{32}$/.test(req.params.id) ? ablage.get(req.params.id) : null;
    res.set('cache-control', 'no-store');
    res.set('x-robots-tag', 'noindex');
    if (!x) return res.status(404).type('html').send('<!doctype html><meta charset="utf-8"><p style="font-family:sans-serif">Dieser Druck-Link ist abgelaufen. Bitte im Cockpit erneut „Als PDF“ wählen.</p>');
    res.type('html').send(x.html);
  });
}
