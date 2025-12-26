import { Injectable } from '@angular/core';

// Declaration for the global XLSX variable provided by the CDN
declare const XLSX: any;

export interface SheetData {
  name: string;
  data: any[];
  headers: string[];
  originalRowCount: number;
  cleanedRowCount: number;
}

@Injectable({
  providedIn: 'root'
})
export class ExcelService {

  constructor() { }

  async readExcelFile(file: File, onProgress?: (status: string) => void): Promise<SheetData[]> {
    // SPECIAL HANDLING FOR JSON (SQL Server Exports)
    if (file.name.toLowerCase().endsWith('.json')) {
        return this.readJsonFile(file, onProgress);
    }

    return new Promise((resolve, reject) => {
      const reader = new FileReader();

      reader.onload = async (e: any) => {
        try {
          if (onProgress) onProgress('Leyendo binario del archivo...');
          
          // Yield to UI to show spinner
          await new Promise(r => setTimeout(r, 50));

          const arrayBuffer = e.target.result;
          const data = new Uint8Array(arrayBuffer);
          
          // 1. Read Workbook Structure (Lightweight)
          // dense: true is slightly more memory efficient
          const workbook = XLSX.read(data, { type: 'array', dense: true });
          
          const result: SheetData[] = [];
          const sheetNames = workbook.SheetNames;
          const totalSheets = sheetNames.length;

          // 2. Iterate Sheets
          for (let i = 0; i < totalSheets; i++) {
            const sheetName = sheetNames[i];
            const worksheet = workbook.Sheets[sheetName];
            
            // Get dimensions
            const rangeStr = worksheet['!ref'];
            if (!rangeStr) continue; // Empty sheet
            
            const range = XLSX.utils.decode_range(rangeStr);
            const totalRows = range.e.r - range.s.r + 1;

            if (onProgress) onProgress(`Analizando hoja ${i + 1}/${totalSheets}: ${sheetName} (${totalRows} filas)...`);
            await new Promise(r => setTimeout(r, 10));

            // CONFIG: Chunk Size
            // Processing 5000 rows at a time prevents UI freeze
            const CHUNK_SIZE = 5000;
            
            // SAFETY: For massive sheets (>200k rows), skip deep deduplication to save RAM
            const SAFE_MODE_LIMIT = 200000;
            const useSafeMode = totalRows > SAFE_MODE_LIMIT;

            let headers: string[] = [];
            let headerRowIndex = -1;
            let finalData: any[] = [];
            
            // Deduplication Map (RowSignature -> RowObject)
            // In Safe Mode, we skip this to avoid OOM
            const uniqueRowsRaw = new Set<string>();

            // 3. Process in Chunks
            for (let startRow = range.s.r; startRow <= range.e.r; startRow += CHUNK_SIZE) {
               
               // Yield every chunk to keep browser responsive
               if (startRow > range.s.r) {
                  const percent = Math.round(((startRow - range.s.r) / totalRows) * 100);
                  if (onProgress) onProgress(`Hoja "${sheetName}": ${percent}% (Fila ${startRow} de ${totalRows})...`);
                  await new Promise(r => setTimeout(r, 0));
               }

               const endRow = Math.min(startRow + CHUNK_SIZE - 1, range.e.r);
               
               // Define chunk range
               const chunkRange = { s: { c: range.s.c, r: startRow }, e: { c: range.e.c, r: endRow } };
               
               // Read ONLY this chunk into memory (Array of Arrays)
               const chunkData: any[][] = XLSX.utils.sheet_to_json(worksheet, { 
                   header: 1, 
                   range: chunkRange,
                   defval: null // Consistent length
               });

               if (!chunkData || chunkData.length === 0) continue;

               // --- PHASE A: FIND HEADERS (Only in first relevant chunk) ---
               if (headers.length === 0) {
                   // Search for header in this chunk
                   for (let r = 0; r < chunkData.length; r++) {
                       const row = chunkData[r];
                       const isHeaderCandidate = row && row.some((c: any) => typeof c === 'string' && c.trim().length > 0);
                       
                       if (isHeaderCandidate) {
                           // Found it!
                           // Normalize Headers
                           const headerCounts: {[key: string]: number} = {};
                           row.forEach((h: any, colIdx: number) => {
                                let rawName = (h !== null && h !== undefined) ? String(h) : `COL_${colIdx+1}`;
                                let cleanName = rawName.trim()
                                    .replace(/\s+/g, '_')
                                    .replace(/[^a-zA-Z0-9_]/g, '')
                                    .toUpperCase();
                                
                                if (cleanName === '') cleanName = `COL_${colIdx+1}`;

                                if (headerCounts[cleanName]) {
                                    headerCounts[cleanName]++;
                                    cleanName = `${cleanName}_${headerCounts[cleanName]}`;
                                } else {
                                    headerCounts[cleanName] = 1;
                                }
                                headers.push(cleanName);
                           });

                           // Mark where data begins (next row inside this chunk, or next chunk)
                           // We need to process the REST of this chunk as data
                           headerRowIndex = startRow + r;
                           
                           // Process remaining rows in this current chunk as data
                           const remainingRows = chunkData.slice(r + 1);
                           this.processChunkData(remainingRows, headers, finalData, uniqueRowsRaw, useSafeMode);
                           break; // Exit header search loop
                       }
                   }
               } else {
                   // --- PHASE B: PROCESS DATA CHUNK ---
                   // Headers already found, treat entire chunk as data
                   this.processChunkData(chunkData, headers, finalData, uniqueRowsRaw, useSafeMode);
               }
            }

            // Finished Sheet
            if (finalData.length > 0 || headers.length > 0) {
               result.push({
                   name: sheetName,
                   headers: headers,
                   data: finalData,
                   originalRowCount: totalRows - (headerRowIndex > -1 ? headerRowIndex : 0),
                   cleanedRowCount: finalData.length
               });
            }
          }
          
          if (onProgress) onProgress('Finalizando...');
          resolve(result);

        } catch (error) {
          console.error("Error parsing Excel:", error);
          reject(error);
        }
      };

      reader.onerror = (error) => reject(error);
      reader.readAsArrayBuffer(file);
    });
  }

  // Helper for JSON Files (SQL Server Exports)
  private async readJsonFile(file: File, onProgress?: (status: string) => void): Promise<SheetData[]> {
     if (onProgress) onProgress("Leyendo archivo JSON...");
     try {
         const text = await file.text();
         let jsonData = JSON.parse(text);
         
         if (!Array.isArray(jsonData)) {
             // Handle single object output or nested structures
             // If SQL Server outputted a wrapped object, try to find the array
             if (jsonData && typeof jsonData === 'object') {
                 const keys = Object.keys(jsonData);
                 // If it has a key that is an array, take it
                 const arrKey = keys.find(k => Array.isArray(jsonData[k]));
                 if (arrKey) {
                     jsonData = jsonData[arrKey];
                 } else {
                     // Wrap single object
                     jsonData = [jsonData];
                 }
             } else {
                 throw new Error("El JSON no tiene formato de lista de registros.");
             }
         }

         if (jsonData.length === 0) return [];

         // Extract Headers from first object
         const headers = Object.keys(jsonData[0]).map(h => 
            h.trim().replace(/\s+/g, '_').toUpperCase()
         );

         // Map Data to ensure consistency
         const finalData = jsonData.map((row: any) => {
             const newRow: any = {};
             // We iterate headers to ensure order and key matching (case insensitive mapping)
             headers.forEach(h => {
                // Find matching key in raw row
                const rawKey = Object.keys(row).find(k => k.trim().replace(/\s+/g, '_').toUpperCase() === h);
                if (rawKey) {
                    newRow[h] = row[rawKey];
                } else {
                    newRow[h] = null;
                }
             });
             return newRow;
         });

         return [{
             name: file.name.replace('.json', ''),
             headers: headers,
             data: finalData,
             originalRowCount: finalData.length,
             cleanedRowCount: finalData.length
         }];

     } catch (e) {
         console.error(e);
         throw new Error("Error al leer JSON. Asegúrese de que sea un array de objetos.");
     }
  }

  // Helper to process a batch of raw rows and append to finalData
  private processChunkData(rows: any[][], headers: string[], finalData: any[], uniqueSet: Set<string>, safeMode: boolean) {
      for (const row of rows) {
          if (!row) continue;

          // 1. Fast Empty Check
          let hasContent = false;
          for (const cell of row) {
              if (cell !== null && cell !== undefined && String(cell).trim() !== '') {
                  hasContent = true;
                  break;
              }
          }
          if (!hasContent) continue;

          // 2. Deduplication (Skip in Safe Mode for speed/memory)
          if (!safeMode) {
              const sig = JSON.stringify(row);
              if (uniqueSet.has(sig)) continue;
              uniqueSet.add(sig);
          }

          // 3. Map to Object
          const obj: any = {};
          for (let c = 0; c < headers.length; c++) {
              let val = row[c];
              if (typeof val === 'string') {
                  val = val.trim();
                  if (val === '') val = null;
              }
              if (val === undefined) val = null;
              obj[headers[c]] = val;
          }
          finalData.push(obj);
      }
  }

  exportDataToExcel(sheets: SheetData[], fileName: string) {
    const wb = XLSX.utils.book_new();

    sheets.forEach(sheet => {
      const ws = XLSX.utils.json_to_sheet(sheet.data);
      if (sheet.headers.length > 0) {
        const wscols = sheet.headers.map(() => ({ wch: 20 })); // Wider columns
        ws['!cols'] = wscols;
      }
      XLSX.utils.book_append_sheet(wb, ws, sheet.name);
    });

    const cleanName = fileName.replace('.xlsx', '').replace('.xls', '').replace('.json', '').replace('.csv', '') + '_Depurado.xlsx';
    XLSX.writeFile(wb, cleanName);
  }

  exportDataToJson(sheets: SheetData[], fileName: string) {
      // Export mapping: { "SheetName": [data...], "Sheet2": [data...] }
      const exportObj: {[key:string]: any[]} = {};
      
      sheets.forEach(sheet => {
          exportObj[sheet.name] = sheet.data;
      });

      const jsonStr = JSON.stringify(exportObj, null, 2);
      const blob = new Blob([jsonStr], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      
      const link = document.createElement("a");
      link.href = url;
      link.download = fileName.replace('.xlsx', '').replace('.xls', '').replace('.json', '').replace('.csv', '') + '_PowerBI.json';
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
  }

  exportConsolidatedData(groupedData: { [key: string]: any[] }, baseFileName: string) {
    const wb = XLSX.utils.book_new();
    const sheetNamesUsed = new Set<string>();
    
    // For each service (group), create a sheet
    Object.entries(groupedData).forEach(([serviceName, rows]) => {
      // Excel sheet names are limited to 31 chars and cannot contain certain symbols
      let safeSheetName = serviceName
        .replace(/[\[\]\*\?\/\\\:]/g, '') // Remove forbidden chars
        .substring(0, 31);
      
      if (safeSheetName.trim() === '') safeSheetName = 'Sin_Nombre';

      // Check if sheet name already exists (collision handling)
      let uniqueName = safeSheetName;
      let counter = 1;
      while (sheetNamesUsed.has(uniqueName.toLowerCase())) {
         counter++;
         const suffix = `_${counter}`;
         uniqueName = safeSheetName.substring(0, 31 - suffix.length) + suffix;
      }
      
      sheetNamesUsed.add(uniqueName.toLowerCase());

      const ws = XLSX.utils.json_to_sheet(rows);
      
      if (rows.length > 0) {
        const headers = Object.keys(rows[0]);
        const wscols = headers.map(() => ({ wch: 25 }));
        ws['!cols'] = wscols;
      }

      XLSX.utils.book_append_sheet(wb, ws, uniqueName);
    });

    const cleanName = baseFileName.replace('.xlsx', '').replace('.xls', '').replace('.json', '').replace('.csv', '') + '_Consolidado_Servicios.xlsx';
    XLSX.writeFile(wb, cleanName);
  }
}