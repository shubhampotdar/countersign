/** Browser entry point: fonts, styles, the router and the app. */
import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { BrowserRouter } from 'react-router-dom';
// oxlint-disable-next-line import/no-unassigned-import -- registers the Inter font face; nothing to bind
import '@fontsource-variable/inter';
// oxlint-disable-next-line import/no-unassigned-import -- the app's stylesheet, injected by Vite
import './styles/index.css';
import { App } from './App';

const root = document.getElementById('root');
if (!root) throw new Error('index.html has no #root element to render into');

createRoot(root).render(
  <StrictMode>
    <BrowserRouter>
      <App />
    </BrowserRouter>
  </StrictMode>,
);
