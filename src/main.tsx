import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import App from './App';
import './index.css';
import { startDevBridge } from './dev/bridge';

/** Mode sombre : suit le thème d'Office dans PowerPoint, sinon celui du système. */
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

Office.onReady(() => {
  applyColorScheme();
  if (import.meta.env.DEV) startDevBridge();
  createRoot(document.getElementById('root')!).render(
    <StrictMode>
      <App />
    </StrictMode>
  );
});
