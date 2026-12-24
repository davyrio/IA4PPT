import { ComponentType, StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { isAdminHash } from './apps/app';
import { currentApp } from './apps/current';
import './index.css';

/** Mode sombre : suit le thème d'Office dans une application Office, sinon celui du système. */
function applyColorScheme() {
  let dark = window.matchMedia?.('(prefers-color-scheme: dark)').matches ?? false;
  const bg = typeof Office !== 'undefined' ? Office.context?.officeTheme?.bodyBackgroundColor : undefined;
  if (bg && /^#?[0-9a-f]{6}$/i.test(bg)) {
    const hex = bg.replace('#', '');
    const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
    dark = 0.2126 * r + 0.7152 * g + 0.0722 * b < 0.5;
  }
  document.documentElement.classList.toggle('dark', dark);
}

/** /powerpoint, /outlook : volets ; /#admin : administration. Chacun ne charge que son code. */
const admin = isAdminHash(location.hash);
const load = (): Promise<{ default: ComponentType }> => (admin ? import('./admin/ui/AdminApp') : currentApp === 'outlook' ? import('./outlook/App') : import('./App'));

// Passage du volet à l'administration, ou l'inverse : autre application, la page est rechargée
window.addEventListener('hashchange', () => {
  if (isAdminHash(location.hash) !== admin) location.reload();
});

document.documentElement.dataset.app = admin ? 'admin' : currentApp;
document.title = admin ? 'InexIA · Administration' : 'InexIA';

Office.onReady(async () => {
  applyColorScheme();
  if (import.meta.env.DEV && !admin) void import('./dev/bridge').then((m) => m.startDevBridge());
  const { default: App } = await load();
  createRoot(document.getElementById('root')!).render(
    <StrictMode>
      <App />
    </StrictMode>
  );
});
