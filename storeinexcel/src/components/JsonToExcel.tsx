import React, { useState } from 'react';
import * as XLSX from 'xlsx';

const JsonToExcel: React.FC = () => {
  const [jsonData, setJsonData] = useState<string>('');
  const [fileName, setFileName] = useState<string>('export');
  const [error, setError] = useState<string>('');
  const [success, setSuccess] = useState<string>('');
  const [exportFormat, setExportFormat] = useState<string>('xlsx');

  const handleFileUpload = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const content = e.target?.result as string;
        JSON.parse(content);
        setJsonData(content);
        setError('');
        setSuccess('JSON file loaded successfully');
      } catch (err) {
        setError('Invalid JSON file');
        setJsonData('');
      }
    };
    reader.readAsText(file);
  };

  const handleJsonInputChange = (event: React.ChangeEvent<HTMLTextAreaElement>) => {
    setJsonData(event.target.value);
    setSuccess('');
  };

  const validateAndConvert = () => {
    if (!jsonData.trim()) {
      setError('Please enter or upload JSON data');
      return;
    }

    try {
      const data = JSON.parse(jsonData);
      exportToExcel(data);
    } catch (err) {
      setError('Invalid JSON format: ' + (err instanceof Error ? err.message : 'Unknown error'));
    }
  };

  const exportToExcel = (data: any) => {
    try {
      let worksheetData: any[] = [];

      // Handle different data types
      if (Array.isArray(data)) {
        if (data.length === 0) {
          setError('JSON array is empty');
          return;
        }
        worksheetData = data;
      } else if (typeof data === 'object' && data !== null) {
        worksheetData = [data];
      } else {
        setError('JSON must be an object or array of objects');
        return;
      }

      // Flatten nested objects for better Excel compatibility
      const flattenedData = worksheetData.map(item => {
        const flattened: any = {};
        Object.keys(item).forEach(key => {
          const value = item[key];
          if (typeof value === 'object' && value !== null && !Array.isArray(value)) {
            // Convert nested objects to JSON string
            flattened[key] = JSON.stringify(value);
          } else if (Array.isArray(value)) {
            // Convert arrays to comma-separated string
            flattened[key] = value.join(', ');
          } else {
            flattened[key] = value;
          }
        });
        return flattened;
      });

      // Create worksheet
      const worksheet = XLSX.utils.json_to_sheet(flattenedData);

      // Auto-fit columns based on content
      const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1');
      const colWidths: any[] = [];
      
      for (let C = range.s.c; C <= range.e.c; ++C) {
        let maxWidth = 10;
        for (let R = range.s.r; R <= range.e.r; ++R) {
          const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
          const cell = worksheet[cellAddress];
          if (cell && cell.v) {
            const cellLength = String(cell.v).length;
            maxWidth = Math.max(maxWidth, cellLength);
          }
        }
        colWidths.push({ wch: Math.min(maxWidth + 2, 50) });
      }
      worksheet['!cols'] = colWidths;

      // Create workbook and append worksheet
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, 'Sheet1');

      const excelFileName = fileName.trim() || 'export';

      // Export based on selected format
      let mimeType = '';
      let fileExtension = '';
      let bookType: any = 'xlsx';

      switch (exportFormat) {
        case 'xlsx':
          mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
          fileExtension = 'xlsx';
          bookType = 'xlsx';
          break;
        case 'xls':
          mimeType = 'application/vnd.ms-excel';
          fileExtension = 'xls';
          bookType = 'xls';
          break;
        case 'csv':
          mimeType = 'text/csv';
          fileExtension = 'csv';
          bookType = 'csv';
          break;
        case 'ods':
          mimeType = 'application/vnd.oasis.opendocument.spreadsheet';
          fileExtension = 'ods';
          bookType = 'ods';
          break;
        case 'html':
          mimeType = 'text/html';
          fileExtension = 'html';
          bookType = 'html';
          break;
        case 'txt':
          mimeType = 'text/plain';
          fileExtension = 'txt';
          bookType = 'txt';
          break;
        default:
          mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
          fileExtension = 'xlsx';
          bookType = 'xlsx';
      }

      // Generate buffer and create blob with proper MIME type
      const excelBuffer = XLSX.write(workbook, { bookType: bookType, type: 'array' });
      const blob = new Blob([excelBuffer], { type: mimeType });

      // Create download link
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${excelFileName}.${fileExtension}`;
      document.body.appendChild(link);
      link.click();
      
      // Cleanup
      document.body.removeChild(link);
      URL.revokeObjectURL(url);

      setSuccess(`File downloaded successfully as ${fileExtension.toUpperCase()}!`);
      setError('');
    } catch (err) {
      setError('Error exporting file: ' + (err instanceof Error ? err.message : 'Unknown error'));
    }
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100 py-12 px-4">
      <div className="max-w-4xl mx-auto">
        <div className="bg-white rounded-lg shadow-xl p-8">
          <h1 className="text-4xl font-bold text-gray-800 mb-2">JSON to Spreadsheet Converter</h1>
          <p className="text-gray-600 mb-8">Convert your JSON data to multiple spreadsheet formats instantly</p>

          {/* Upload Section */}
          <div className="mb-8">
            <label className="block text-sm font-semibold text-gray-700 mb-4">Upload JSON File</label>
            <input
              type="file"
              accept=".json"
              onChange={handleFileUpload}
              className="w-full px-4 py-3 border-2 border-dashed border-blue-300 rounded-lg cursor-pointer hover:border-blue-500 transition"
            />
          </div>

          {/* OR Divider */}
          <div className="flex items-center mb-8">
            <div className="flex-1 border-t-2 border-gray-300"></div>
            <span className="px-4 text-gray-500 font-semibold">OR</span>
            <div className="flex-1 border-t-2 border-gray-300"></div>
          </div>

          {/* JSON Input Section */}
          <div className="mb-8">
            <label className="block text-sm font-semibold text-gray-700 mb-4">Paste JSON Data</label>
            <textarea
              value={jsonData}
              onChange={handleJsonInputChange}
              placeholder='Enter JSON data here... Example: [{"name":"John","age":30},{"name":"Jane","age":25}]'
              className="w-full h-64 px-4 py-3 border-2 border-gray-300 rounded-lg font-mono text-sm focus:outline-none focus:border-blue-500 resize-none"
            />
          </div>

          {/* File Name Input */}
          <div className="mb-8">
            <label className="block text-sm font-semibold text-gray-700 mb-2">Export File Name</label>
            <input
              type="text"
              value={fileName}
              onChange={(e) => setFileName(e.target.value)}
              placeholder="export"
              className="w-full px-4 py-2 border-2 border-gray-300 rounded-lg focus:outline-none focus:border-blue-500"
            />
          </div>

          {/* Export Format Selection */}
          <div className="mb-8">
            <label className="block text-sm font-semibold text-gray-700 mb-4">Select Export Format</label>
            <div className="grid grid-cols-2 md:grid-cols-3 gap-4">
              <button
                onClick={() => setExportFormat('xlsx')}
                className={`p-4 border-2 rounded-lg transition ${
                  exportFormat === 'xlsx'
                    ? 'border-blue-500 bg-blue-50 text-blue-700'
                    : 'border-gray-300 hover:border-blue-300'
                }`}
              >
                <div className="text-2xl mb-2">📊</div>
                <div className="font-semibold">Excel (XLSX)</div>
                <div className="text-xs text-gray-500">Google Sheets, Excel</div>
              </button>

              <button
                onClick={() => setExportFormat('xls')}
                className={`p-4 border-2 rounded-lg transition ${
                  exportFormat === 'xls'
                    ? 'border-blue-500 bg-blue-50 text-blue-700'
                    : 'border-gray-300 hover:border-blue-300'
                }`}
              >
                <div className="text-2xl mb-2">📗</div>
                <div className="font-semibold">Excel 97-2003</div>
                <div className="text-xs text-gray-500">Legacy Excel</div>
              </button>

              <button
                onClick={() => setExportFormat('csv')}
                className={`p-4 border-2 rounded-lg transition ${
                  exportFormat === 'csv'
                    ? 'border-blue-500 bg-blue-50 text-blue-700'
                    : 'border-gray-300 hover:border-blue-300'
                }`}
              >
                <div className="text-2xl mb-2">📄</div>
                <div className="font-semibold">CSV</div>
                <div className="text-xs text-gray-500">Comma Separated</div>
              </button>

              <button
                onClick={() => setExportFormat('ods')}
                className={`p-4 border-2 rounded-lg transition ${
                  exportFormat === 'ods'
                    ? 'border-blue-500 bg-blue-50 text-blue-700'
                    : 'border-gray-300 hover:border-blue-300'
                }`}
              >
                <div className="text-2xl mb-2">📑</div>
                <div className="font-semibold">ODS</div>
                <div className="text-xs text-gray-500">LibreOffice, OpenOffice</div>
              </button>

              <button
                onClick={() => setExportFormat('html')}
                className={`p-4 border-2 rounded-lg transition ${
                  exportFormat === 'html'
                    ? 'border-blue-500 bg-blue-50 text-blue-700'
                    : 'border-gray-300 hover:border-blue-300'
                }`}
              >
                <div className="text-2xl mb-2">🌐</div>
                <div className="font-semibold">HTML Table</div>
                <div className="text-xs text-gray-500">Web Browser</div>
              </button>

              <button
                onClick={() => setExportFormat('txt')}
                className={`p-4 border-2 rounded-lg transition ${
                  exportFormat === 'txt'
                    ? 'border-blue-500 bg-blue-50 text-blue-700'
                    : 'border-gray-300 hover:border-blue-300'
                }`}
              >
                <div className="text-2xl mb-2">📝</div>
                <div className="font-semibold">Text (TXT)</div>
                <div className="text-xs text-gray-500">Plain Text</div>
              </button>
            </div>
          </div>

          {/* Messages */}
          {error && (
            <div className="mb-6 p-4 bg-red-100 border-l-4 border-red-500 text-red-700 rounded">
              <p className="font-semibold">Error</p>
              <p>{error}</p>
            </div>
          )}

          {success && (
            <div className="mb-6 p-4 bg-green-100 border-l-4 border-green-500 text-green-700 rounded">
              <p className="font-semibold">Success</p>
              <p>{success}</p>
            </div>
          )}

          {/* Convert Button */}
          <button
            onClick={validateAndConvert}
            className="w-full bg-gradient-to-r from-blue-500 to-indigo-600 hover:from-blue-600 hover:to-indigo-700 text-white font-bold py-3 px-6 rounded-lg transition transform hover:scale-105 active:scale-95"
          >
            Convert & Download {exportFormat.toUpperCase()}
          </button>

          {/* Info Section */}
          <div className="mt-8 p-6 bg-blue-50 rounded-lg border-l-4 border-blue-500">
            <h3 className="text-lg font-semibold text-blue-900 mb-3">How to Use</h3>
            <ul className="text-blue-800 space-y-2">
              <li>✓ Upload a JSON file or paste JSON data directly</li>
              <li>✓ JSON must be an object or array of objects</li>
              <li>✓ Enter a file name for your export</li>
              <li>✓ Select your preferred format (XLSX for Google Sheets/Excel)</li>
              <li>✓ Click "Convert & Download" to get your file</li>
            </ul>
            <div className="mt-4 pt-4 border-t border-blue-200">
              <h4 className="font-semibold text-blue-900 mb-2">Format Guide:</h4>
              <ul className="text-blue-800 text-sm space-y-1">
                <li>• <strong>XLSX</strong> - Works with Google Sheets, Excel, LibreOffice</li>
                <li>• <strong>CSV</strong> - Universal format, opens in any text editor</li>
                <li>• <strong>ODS</strong> - Native format for LibreOffice Calc</li>
                <li>• <strong>HTML</strong> - View as a table in web browsers</li>
              </ul>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default JsonToExcel;
