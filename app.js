import * as XLSX from 'https://esm.sh/xlsx@0.18.5';

const fileInput = document.getElementById('file-input');
const fileName = document.getElementById('file-name');
const processBtn = document.getElementById('process-btn');
const resultSection = document.getElementById('result-section');
const tableContainer = document.getElementById('table-container');
const downloadBtn = document.getElementById('download-btn');

let currentFile = null;
let processedData = null;

fileInput.addEventListener('change', (e) => {
  const file = e.target.files[0];
  if (file) {
    currentFile = file;
    fileName.textContent = file.name;
    processBtn.disabled = false;
  }
});

processBtn.addEventListener('click', async () => {
  if (!currentFile) return;

  const data = await readExcelFile(currentFile);
  processedData = transformData(data);
  displayTable(processedData);
  resultSection.hidden = false;
});

downloadBtn.addEventListener('click', () => {
  if (!processedData) return;
  downloadExcel(processedData);
});

async function readExcelFile(file) {
  return new Promise((resolve) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const workbook = XLSX.read(e.target.result, { type: 'binary' });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const data = XLSX.utils.sheet_to_json(firstSheet);
      resolve(data);
    };
    reader.readAsBinaryString(file);
  });
}

function transformData(data) {
  // Group by SKU
  const grouped = {};
  
  data.forEach(row => {
    const sku = row['SKU'] || row['sku'];
    const marca = row['Marca'] || row['marca'];
    const campo = row['Nombre del campo'] || row['nombre del campo'];
    const valor = row['Valores de especificación'] || row['valores de especificación'];
    
    if (!sku) return;
    
    if (!grouped[sku]) {
      grouped[sku] = {
        SKU: sku,
        Marca: marca,
        fields: {}
      };
    }
    
    if (campo && valor !== undefined && valor !== null) {
      grouped[sku].fields[campo] = valor;
    }
  });
  
  // Get all unique field names
  const allFields = new Set();
  Object.values(grouped).forEach(item => {
    Object.keys(item.fields).forEach(field => allFields.add(field));
  });
  
  // Convert to array format
  const result = Object.values(grouped).map(item => {
    const row = {
      SKU: item.SKU,
      Marca: item.Marca
    };
    
    allFields.forEach(field => {
      row[field] = item.fields[field] || '';
    });
    
    return row;
  });
  
  return result;
}

function displayTable(data) {
  if (!data || data.length === 0) {
    tableContainer.innerHTML = '<p style="padding: 20px;">No data to display</p>';
    return;
  }
  
  const headers = Object.keys(data[0]);
  
  let html = '<table><thead><tr>';
  headers.forEach(header => {
    html += `<th>${header}</th>`;
  });
  html += '</tr></thead><tbody>';
  
  data.forEach(row => {
    html += '<tr>';
    headers.forEach(header => {
      html += `<td>${row[header]}</td>`;
    });
    html += '</tr>';
  });
  
  html += '</tbody></table>';
  tableContainer.innerHTML = html;
}

function downloadExcel(data) {
  const ws = XLSX.utils.json_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Processed Data');
  XLSX.writeFile(wb, 'processed_data.xlsx');
}