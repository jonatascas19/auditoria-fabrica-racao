import React from 'react'
import ReactDOM from 'react-dom/client'
import App from './App'
import './styles.css'
import './summary.css'
import './blue-theme.css'
import './filters.css'
import './responsive.css'
import './performance.css'
import './document-audit.css'

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode><App /></React.StrictMode>,
)
