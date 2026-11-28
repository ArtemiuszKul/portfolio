// Portfolio build of the Reels Manager landing page: just the landing, no backend, no sign-in.
import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { MemoryRouter } from 'react-router-dom';
import { ThemeProvider } from '@rm/context/ThemeContext';
import Landing from '@rm/pages/Landing';
import '@rm/styles/global.css';

// Links that would leave the landing (sign in, create account) are demo buttons here:
// mark them for the portfolio's shared/common.js, which shows its "demo button" note.
window.addEventListener(
  'click',
  (e) => {
    const a = (e.target as Element | null)?.closest?.('a[href]');
    if (!a || a.closest('.demo-bar')) return;
    if ((a.getAttribute('href') || '').startsWith('#')) return;
    a.setAttribute('data-stub', '');
    e.preventDefault();
  },
  true,
);

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <MemoryRouter initialEntries={['/welcome']}>
      <ThemeProvider>
        <Landing />
      </ThemeProvider>
    </MemoryRouter>
  </StrictMode>,
);
