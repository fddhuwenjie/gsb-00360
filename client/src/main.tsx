import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './index.css'
import App from './App.tsx'
import { SpreadsheetProvider } from './context/SpreadsheetContext'

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <SpreadsheetProvider>
      <App />
    </SpreadsheetProvider>
  </StrictMode>,
)
