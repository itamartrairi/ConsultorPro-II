import './lib/installStorageDecrypt';
import {StrictMode} from 'react';
import {createRoot} from 'react-dom/client';
import { HashRouter } from 'react-router-dom';
import App from './App.tsx';
import './index.css';
import { AuthProvider } from './features/auth/hooks/useAuth';

// Suppress benign Vite dev server HMR websocket closure warnings
if (typeof window !== 'undefined') {
  window.addEventListener('unhandledrejection', (event) => {
    const reason = event?.reason?.message || String(event?.reason || '');
    if (
      reason.includes('WebSocket closed without opened') || 
      reason.includes('failed to connect to websocket') ||
      reason.includes('vite')
    ) {
      event.preventDefault();
    }
  });

  window.addEventListener('error', (event) => {
    const msg = event?.message || '';
    if (
      msg.includes('WebSocket closed without opened') ||
      msg.includes('failed to connect to websocket')
    ) {
      event.preventDefault();
    }
  });
}

import { ErrorBoundary } from './components/ErrorBoundary';
import { migrarCacheLocalParaIndexedDB } from './lib/aiCache';

// Libera espaço no localStorage (cache antigo da IA → IndexedDB) depois que a tela abre
if (typeof window !== 'undefined') {
  window.setTimeout(() => {
    migrarCacheLocalParaIndexedDB()
      .then(r => { if (r.removidos) console.info(`[Armazenamento] ${r.removidos} item(ns) antigos liberados do localStorage.`); })
      .catch(() => {});
  }, 4000);
}

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <ErrorBoundary>
      <HashRouter>
        <AuthProvider>
          <App />
        </AuthProvider>
      </HashRouter>
    </ErrorBoundary>
  </StrictMode>,
);
