// LTspice to Excel – helles/dunkles Design. Läuft im <head>, damit beim Laden nichts aufblitzt.
// Ohne eigene Wahl gilt die Einstellung des Geräts; eine Wahl über den Regler merkt sich der Browser (localStorage „theme“).
// Copyright (c) 2026 J4NN1KLA5 – Lizenz: AGPL-3.0
function applyTheme(dark) {
  document.documentElement.setAttribute('data-theme', dark ? 'dark' : 'light');
  var m = document.querySelector('meta[name="theme-color"]');
  if (m) m.content = dark ? '#111827' : '#F3F5F9';
}
(function () {
  var saved = null;
  try { saved = localStorage.getItem('theme'); } catch (e) {}   // gesperrter Speicher: dann eben Systemeinstellung
  applyTheme(saved ? saved === 'dark' : window.matchMedia('(prefers-color-scheme: dark)').matches);
})();
