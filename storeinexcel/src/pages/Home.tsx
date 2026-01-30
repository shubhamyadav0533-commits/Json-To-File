import React from 'react';
import { Link } from 'react-router-dom';

const Home: React.FC = () => {
  return (
    <div className="min-h-screen bg-gradient-to-br from-indigo-600 via-purple-600 to-pink-600 flex items-center justify-center px-4">
      <div className="text-center">
        <h1 className="text-6xl font-bold text-white mb-4">Welcome to StoreInExcel</h1>
        <p className="text-xl text-indigo-100 mb-8 max-w-2xl mx-auto">
          Effortlessly convert your JSON data to Excel spreadsheets. Perfect for data management, reporting, and sharing.
        </p>
        
        <div className="space-y-4">
          <Link
            to="/converter"
            className="inline-block bg-white hover:bg-gray-100 text-indigo-600 font-bold py-4 px-8 rounded-lg transition transform hover:scale-105 active:scale-95 shadow-lg"
          >
            Start Converting
          </Link>
        </div>

        <div className="mt-16 grid grid-cols-1 md:grid-cols-3 gap-8 max-w-4xl mx-auto">
          <div className="bg-white bg-opacity-20 backdrop-blur-lg rounded-lg p-6 text-white">
            <h3 className="text-2xl font-bold mb-2">📤 Easy Upload</h3>
            <p>Upload JSON files or paste data directly</p>
          </div>
          <div className="bg-white bg-opacity-20 backdrop-blur-lg rounded-lg p-6 text-white">
            <h3 className="text-2xl font-bold mb-2">⚡ Fast Conversion</h3>
            <p>Instant conversion to Excel format</p>
          </div>
          <div className="bg-white bg-opacity-20 backdrop-blur-lg rounded-lg p-6 text-white">
            <h3 className="text-2xl font-bold mb-2">💾 Download Ready</h3>
            <p>Download your Excel file immediately</p>
          </div>
        </div>
      </div>
    </div>
  );
};

export default Home;
