
import { Column, Row } from './types';

declare const XLSX: any;

export const generateId = () => Math.random().toString(36).substr(2, 9);

export const exportToCSV = (columns: Column[], data: Row[], filename: string) => {
  const headers = columns.map(col => col.name).join(',');
  const rows = data.map(row => 
    columns.map(col => `"${String(row[col.id] || '').replace(/"/g, '""')}"`).join(',')
  ).join('\n');
  
  const csvContent = "\uFEFF" + headers + '\n' + rows;
  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = `${filename}.csv`;
  link.click();
};

export const exportToExcel = (columns: Column[], data: Row[], filename: string) => {
  const wsData = [
    columns.map(col => col.name),
    ...data.map(row => columns.map(col => row[col.id] || ''))
  ];
  
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(wsData);
  XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
  XLSX.writeFile(wb, `${filename}.xlsx`);
};

export const parseCSV = (text: string): { headers: string[], rows: any[] } => {
  const lines = text.split(/\r?\n/);
  if (lines.length === 0) return { headers: [], rows: [] };
  
  const headers = lines[0].split(',').map(h => h.trim().replace(/^"|"$/g, ''));
  const rows = lines.slice(1)
    .filter(line => line.trim())
    .map(line => line.split(',').map(v => v.trim().replace(/^"|"$/g, '')));
    
  return { headers, rows };
};
