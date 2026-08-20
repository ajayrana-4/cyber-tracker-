// The storage shim MUST be imported before App — App's very first render
// calls window.storage.get(...) inside a useEffect, so window.storage has
// to already exist by the time that runs. Side-effect import (no named
// exports) — it just attaches window.storage as soon as this file loads.
import './storage-shim.js';

import React from 'react';
import ReactDOM from 'react-dom/client';
import App from './App.jsx';
import './index.css';

ReactDOM.createRoot(document.getElementById('root')).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>
);
