import React from 'react'
import ReactDOM from 'react-dom/client'
import App from './App.jsx'

/**
 * [main.jsx의 역할]
 * 1. index.html에 있는 <div id="root"></div> 요소를 찾습니다.
 * 2. ReactDOM.createRoot를 통해 리액트 엔진을 해당 위치에 설치합니다.
 * 3. <App /> (우리가 만든 재고관리 시스템)을 화면에 실제로 그려냅니다.
 */
ReactDOM.createRoot(document.getElementById('root')).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>,
)