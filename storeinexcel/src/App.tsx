import { BrowserRouter as Router, Routes, Route } from 'react-router-dom';
import Home from './pages/Home';
import JsonToExcel from './components/JsonToExcel';
import './App.css'

function App() {
  return (
    <Router>
      <Routes>
        <Route path="/" element={<Home />} />
        <Route path="/converter" element={<JsonToExcel />} />
      </Routes>
    </Router>
  )
}

export default App
