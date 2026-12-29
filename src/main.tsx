import React from 'react';
import ReactDOM from 'react-dom/client';
import { registerSW } from 'virtual:pwa-register';
import { App } from './App';
import { ConfirmProvider } from './components/ConfirmProvider';
import './index.css';

registerSW({
  immediate: true,
  onRegisteredSW() {
    // PWA Service Worker active for offline support
  }
});

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <ConfirmProvider>
      <App />
    </ConfirmProvider>
  </React.StrictMode>
);
