import React from 'react';
import { createRoot } from 'react-dom/client';
import './styles.css';
import { Workbook } from './engine/workbook';
import { initStore } from './app/store';
import { App } from './app/App';
import { ErrorBoundary } from './app/components/ErrorBoundary';
import { loadLocal, STORAGE_KEY } from './app/actions';
import { isUntouchedDemo } from './app/legacyDemo';

const wb = new Workbook();
// start blank unless this browser holds the visitor's own work
const stored = loadLocal();
const saved = isUntouchedDemo(stored) ? null : stored;
let restored = false;
if (saved) {
  try {
    wb.loadJSON(saved);
    restored = true;
  } catch (e) {
    // keep the unreadable data instead of letting autosave overwrite it
    try {
      localStorage.setItem(`grid.recovery.${Date.now()}`, localStorage.getItem(STORAGE_KEY) ?? '');
    } catch { /* storage full or blocked */ }
    console.warn('Could not restore the saved workbook; a copy was kept for recovery', e);
  }
}
const store = initStore(wb);
if (restored && saved?.activeSheet && wb.sheet(saved.activeSheet)) store.set({ sheetId: saved.activeSheet });

createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <ErrorBoundary>
      <App />
    </ErrorBoundary>
  </React.StrictMode>,
);

setTimeout(() => (document.querySelector('.grid-host') as HTMLElement)?.focus(), 50);

// expose for debugging in development only
if (import.meta.env.DEV) (window as any).__grid = store;
