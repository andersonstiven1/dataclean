import { Component, signal, computed, inject, effect } from '@angular/core';
import { CommonModule } from '@angular/common';
import { ExcelService, SheetData } from './services/excel.service';
import { GeminiService } from './services/gemini.service';
import { DomSanitizer, SafeHtml } from '@angular/platform-browser';
import { FormsModule } from '@angular/forms';
import mermaid from 'mermaid';

interface PendingAction {
  type: 'edit_cell' | 'delete_row' | 'delete_column' | 'rename_column';
  sheetIndex: number;
  
  // For Cell Edit / Rename
  rowIndex?: number;
  colKey?: string;
  oldValue?: any;
  newValue?: any;

  // For Row Delete
  rowData?: any;
}

interface AdvancedFilter {
  id: number;
  column: string;
  operator: 'contains' | 'equals' | 'starts' | 'ends' | 'gt' | 'lt' | 'neq' | 'range_date' | 'range_num';
  value: string; // For ranges, format "min|max"
  value2?: string; // Optional second value for UI binding
}

interface ColumnStats {
  count: number;
  empty: number;
  unique: number;
  type: 'text' | 'number' | 'date';
  sum?: number;
  avg?: number;
  min?: number;
  max?: number;
}

@Component({
  selector: 'app-root',
  imports: [CommonModule, FormsModule],
  templateUrl: './app.component.html',
  styleUrls: []
})
export class AppComponent {
  private excelService = inject(ExcelService);
  private geminiService = inject(GeminiService);
  private sanitizer: DomSanitizer = inject(DomSanitizer);

  // State Signals
  sheets = signal<SheetData[]>([]);
  activeSheetIndex = signal<number>(0);
  
  // Processing States
  isProcessing = signal<boolean>(false); // Blocks UI (File Reading)
  isAnalyzing = signal<boolean>(false);  // Background (AI)
  
  loadingStatus = signal<string>('Procesando archivo...');
  analysisHtml = signal<string>('');
  activeTab = signal<'data' | 'report' | 'model' | 'consolidate'>('data');
  fileName = signal<string>('');
  
  // Mermaid State
  mermaidCode = signal<string>('');
  mermaidSvg = signal<SafeHtml | null>(null);
  mermaidError = signal<string | null>(null);
  zoomLevel = signal<number>(1);
  
  // Pagination State for Editor
  currentPage = signal<number>(0);
  pageSize = signal<number>(100);
  editorSearchTerm = signal<string>('');
  
  // Consolidation Pagination
  consolidationPage = signal<number>(0);
  consolidationPageSize = signal<number>(100);

  // Concurrency tracking
  private currentFileId = 0;
  
  // Consolidation State
  selectedConsolidationColumn = signal<string>('');
  
  // Consolidation Viewer State
  selectedGroupKey = signal<string | null>(null);
  serviceSearchTerm = signal<string>(''); // Filter sidebar
  globalSearchTerm = signal<string>(''); // Global search
  groupSortOrder = signal<'alpha' | 'count'>('alpha'); 

  // ADVANCED SEARCH STATE
  advancedFilters = signal<AdvancedFilter[]>([]);
  newFilterColumn = signal<string>('');
  newFilterOperator = signal<AdvancedFilter['operator']>('contains');
  newFilterValue = signal<string>('');
  newFilterValue2 = signal<string>(''); // For ranges

  // Edit State
  editingCell = signal<{rowIndex: number, colKey: string} | null>(null);
  openHeaderMenu = signal<string | null>(null);

  // Batch Edit / Propagation State
  pendingAction = signal<PendingAction | null>(null);
  showBatchModal = signal<boolean>(false);
  showSheetSelector = signal<boolean>(false);
  selectedBatchSheets = signal<Set<string>>(new Set());
  renameInput = signal<string>(''); 

  // ANALYSIS & FORMULAS STATE
  showAnalysisModal = signal<boolean>(false);
  analysisActiveTab = signal<'stats' | 'formula'>('stats');
  selectedAnalysisCol = signal<string>('');
  currentStats = signal<ColumnStats | null>(null);
  
  // Formula Builder State
  formulaColA = signal<string>('');
  formulaOp = signal<string>('+');
  formulaColB = signal<string>('');
  formulaConstant = signal<string>('');
  formulaUseConstant = signal<boolean>(false);
  formulaResultName = signal<string>('');

  // Power BI Integration
  showPowerBIModal = signal<boolean>(false);

  constructor() {
    // Initialize Mermaid
    try {
      mermaid.initialize({ 
        startOnLoad: false, 
        theme: 'default',
        securityLevel: 'loose',
        er: { useMaxWidth: false }
      });
    } catch (e) {
      console.warn('Mermaid init failed', e);
    }
  }

  // --- COMPUTED SIGNALS (Reactive State) ---

  currentSheet = computed(() => {
    const all = this.sheets();
    const idx = this.activeSheetIndex();
    return all[idx] || null;
  });

  // New: Filtered data for the editor tab
  filteredSheetData = computed(() => {
    const sheet = this.currentSheet();
    const term = this.editorSearchTerm();
    if (!sheet) return [];
    if (!term) return sheet.data;

    const tokens = term.toLowerCase()
      .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
      .split(' ')
      .filter(t => t.trim() !== '');

    if (tokens.length === 0) return sheet.data;

    return sheet.data.filter(row => {
      const rowValues = Object.values(row).map(v => 
          (v !== null && v !== undefined) ? String(v).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "") : ''
      ).join(' ');
      
      return tokens.every(token => rowValues.includes(token));
    });
  });
  
  paginatedSheetData = computed(() => {
    const data = this.filteredSheetData();
    const start = this.currentPage() * this.pageSize();
    return data.slice(start, start + this.pageSize());
  });

  totalPages = computed(() => {
    const data = this.filteredSheetData();
    if (!data) return 0;
    if (this.pageSize() === 0) return 1;
    return Math.ceil(data.length / this.pageSize());
  });

  safeAnalysisHtml = computed(() => {
    return this.sanitizer.bypassSecurityTrustHtml(this.analysisHtml());
  });

  hasData = computed(() => this.sheets().length > 0);

  availableHeaders = computed(() => {
    const headers = new Set<string>();
    this.sheets().forEach(sheet => {
      sheet.headers.forEach(h => headers.add(h));
    });
    return Array.from(headers).sort();
  });

  // Unique values for the currently selected filter column (Autosuggest)
  filterSuggestions = computed(() => {
      const col = this.newFilterColumn();
      if (!col) return [];
      
      const distinct = new Set<string>();
      // Limit suggestion scan to first 1000 items per sheet for performance
      this.sheets().forEach(sheet => {
          // Normalize column lookup
          const normalize = (s:string) => s.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
          const target = normalize(col);
          const actualHeader = sheet.headers.find(h => normalize(h) === target);
          
          if (actualHeader) {
              const data = sheet.data as any[];
              for(let i=0; i<Math.min(data.length, 1000); i++) {
                  const val = data[i][actualHeader];
                  if (val !== null && val !== undefined && val !== '') {
                      distinct.add(String(val));
                  }
                  if (distinct.size > 50) break; // Limit dropdown size
              }
          }
      });
      return Array.from(distinct).sort();
  });


  // 1. Group Data Logic
  derivedConsolidatedData = computed(() => {
    const targetColName = this.selectedConsolidationColumn();
    const currentSheets = this.sheets();

    if (!targetColName) return null;

    const groupedData: {[key: string]: any[]} = {};
    
    // Improved normalization: remove accents (NFD) THEN remove non-alphanumeric.
    const normalizeHeader = (h: string) => h.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9]/g, '');
    
    const normalizedTarget = normalizeHeader(targetColName);

    currentSheets.forEach(sheet => {
      const actualHeader = sheet.headers.find(h => 
          normalizeHeader(h) === normalizedTarget
      );

      if (actualHeader) {
          sheet.data.forEach(row => {
            let rawKey = row[actualHeader];
            let groupKey = 'Sin_Dato';
            
            if (rawKey !== null && rawKey !== undefined && String(rawKey).trim() !== '') {
               groupKey = String(rawKey).trim().toUpperCase(); 
            }

            if (!groupedData[groupKey]) {
              groupedData[groupKey] = [];
            }
            
            const newRow: any = { MES_ORIGEN: sheet.name, ...row };
            groupedData[groupKey].push(newRow);
          });
      }
    });
    return groupedData;
  });

  // 2. Sidebar Groups List
  consolidatedGroups = computed(() => {
    const data = this.derivedConsolidatedData();
    if (!data) return [];

    const groupsList: {name: string, count: number, originalName: string}[] = [];
    
    for (const [key, rows] of Object.entries(data)) {
        groupsList.push({
            name: key, 
            originalName: key,
            count: (rows as any[]).length
        });
    }

    if (this.groupSortOrder() === 'count') {
        groupsList.sort((a, b) => b.count - a.count);
    } else {
        groupsList.sort((a, b) => a.name.localeCompare(b.name));
    }

    return groupsList;
  });

  // 3. Filter Sidebar List
  filteredGroups = computed(() => {
    const all = this.consolidatedGroups();
    const term = this.serviceSearchTerm().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
    if (!term) return all;
    return all.filter(g => g.name.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").includes(term));
  });

  // 4. MAIN SEARCH & FILTER ENGINE
  // Combines: Global Search + Advanced Filters + Group Selection
  currentConsolidatedRows = computed(() => {
      const globalTerm = this.globalSearchTerm();
      const advFilters = this.advancedFilters();
      const selectedGroup = this.selectedGroupKey();
      
      let baseRows: any[] = [];

      // A. Determine Base Set (Optimization: don't flatten everything if we have a group selected)
      if (selectedGroup) {
          const allData = this.derivedConsolidatedData();
          if (allData && allData[selectedGroup]) {
              baseRows = allData[selectedGroup];
          }
      } else {
          // Flatten ALL sheets
          this.sheets().forEach(sheet => {
              sheet.data.forEach(row => {
                  baseRows.push({ MES_ORIGEN: sheet.name, ...row });
              });
          });
      }

      // B. Apply Global Search (Multi-Token)
      if (globalTerm && globalTerm.length >= 2) {
          const tokens = globalTerm.toLowerCase()
              .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
              .split(' ')
              .filter(t => t.trim() !== '');
          
          if (tokens.length > 0) {
              baseRows = baseRows.filter(row => {
                 // Create row signature ONCE per row for speed
                 const rowValues = Object.values(row).map(v => 
                     (v !== null && v !== undefined) ? String(v).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "") : ''
                 ).join(' ');
                 
                 return tokens.every(token => rowValues.includes(token));
              });
          }
      }

      // C. Apply Advanced Filters
      if (advFilters.length > 0) {
          const normalize = (s:string) => s.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
          
          baseRows = baseRows.filter(row => {
              return advFilters.every(filter => {
                  // Find the value in this row (ignoring strict key case if needed)
                  let val = row[filter.column];
                  
                  // Fallback: Fuzzy key search
                  if (val === undefined) {
                      const targetKey = normalize(filter.column);
                      const actualKey = Object.keys(row).find(k => normalize(k) === targetKey);
                      if (actualKey) val = row[actualKey];
                  }

                  if (val === null || val === undefined) val = '';
                  
                  // Range Operations
                  if (filter.operator === 'range_num') {
                      const [min, max] = filter.value.split('|').map(Number);
                      const numVal = Number(val);
                      if (isNaN(numVal)) return false;
                      return numVal >= min && numVal <= max;
                  }

                  if (filter.operator === 'range_date') {
                      const [startStr, endStr] = filter.value.split('|');
                      // Try to parse cell date
                      let dateVal = new Date(String(val)).getTime();
                      // Excel serial number fallback
                      if (isNaN(dateVal) && !isNaN(Number(val)) && Number(val) > 20000) {
                         dateVal = new Date(Math.round((Number(val) - 25569)*86400*1000)).getTime();
                      }
                      
                      const startDate = new Date(startStr).getTime();
                      const endDate = new Date(endStr).getTime();
                      
                      if (isNaN(dateVal)) return false;
                      return dateVal >= startDate && dateVal <= endDate;
                  }

                  // String Operations
                  const strVal = normalize(String(val));
                  const filterVal = normalize(filter.value);

                  switch (filter.operator) {
                      case 'contains': return strVal.includes(filterVal);
                      case 'equals': return strVal === filterVal;
                      case 'starts': return strVal.startsWith(filterVal);
                      case 'ends': return strVal.endsWith(filterVal);
                      case 'neq': return strVal !== filterVal;
                      case 'gt': return !isNaN(Number(val)) && !isNaN(Number(filter.value)) && Number(val) > Number(filter.value);
                      case 'lt': return !isNaN(Number(val)) && !isNaN(Number(filter.value)) && Number(val) < Number(filter.value);
                      default: return true;
                  }
              });
          });
      }

      return baseRows;
  });

  consolidatedHeaders = computed(() => {
     return ['MES_ORIGEN', ...this.availableHeaders()];
  });

  totalConsolidatedPages = computed(() => {
      if (this.consolidationPageSize() === 0) return 1;
      return Math.ceil(this.currentConsolidatedRows().length / this.consolidationPageSize());
  });

  paginatedConsolidatedData = computed(() => {
      const rows = this.currentConsolidatedRows();
      const start = this.consolidationPage() * this.consolidationPageSize();
      return rows.slice(start, start + this.consolidationPageSize());
  });


  // --- METHODS ---

  resetFile() {
      this.sheets.set([]);
      this.activeSheetIndex.set(0);
      this.fileName.set('');
      this.analysisHtml.set('');
      this.mermaidCode.set('');
      this.mermaidSvg.set(null);
      this.mermaidError.set(null);
      this.activeTab.set('data');
      this.advancedFilters.set([]);
      this.globalSearchTerm.set('');
      this.selectedGroupKey.set(null);
      this.isAnalyzing.set(false);
      this.currentFileId++;
  }

  handleHeaderFileUpload(event: Event) {
      const input = event.target as HTMLInputElement;
      if (input.files && input.files.length > 0) {
          this.resetFile();
          this.processFile(input.files[0]);
      }
      input.value = ''; // Reset input
  }

  onFileSelected(event: Event) {
    const input = event.target as HTMLInputElement;
    if (input.files && input.files.length > 0) {
      this.processFile(input.files[0]);
    }
  }

  async processFile(file: File) {
    this.isProcessing.set(true);
    this.loadingStatus.set('Iniciando lectura del archivo...');
    this.fileName.set(file.name);
    
    this.currentFileId++;
    const processId = this.currentFileId;

    try {
      const data = await this.excelService.readExcelFile(file, (status) => {
          if (this.currentFileId === processId) {
             this.loadingStatus.set(status);
          }
      });
      
      if (this.currentFileId !== processId) return;

      if (data.length === 0) {
        alert('El archivo parece estar vacío o no es válido.');
        this.isProcessing.set(false);
        return;
      }

      this.sheets.set(data);
      
      // OPTIMIZATION: Unblock UI immediately after reading data
      this.isProcessing.set(false);
      
      // Start AI Analysis in Background
      this.runAiAnalysis(data, processId);

    } catch (error) {
      console.error(error);
      alert('Error al procesar el archivo. Intente con un archivo más pequeño o verifique el formato.');
      this.isProcessing.set(false);
    }
  }

  // New method for background processing
  async runAiAnalysis(data: SheetData[], processId: number) {
      this.isAnalyzing.set(true);
      
      try {
          // Prepare samples (lightweight)
          const sampleData = data.slice(0, 3).map(s => ({...s, data: s.data.slice(0, 5)}));

          // 1. Generate Report
          const analysis = await this.geminiService.analyzeAndCleanData(sampleData);
          if (this.currentFileId !== processId) return;
          this.analysisHtml.set(analysis);

          // 2. Generate Model
          const modelCode = await this.geminiService.generateDatabaseModel(sampleData);
          if (this.currentFileId !== processId) return;
          this.mermaidCode.set(modelCode);
          
          this.renderMermaid();
      } catch (e) {
          console.error("Background AI Analysis failed", e);
      } finally {
          if (this.currentFileId === processId) {
             this.isAnalyzing.set(false);
          }
      }
  }

  // --- CRUD & EDITING ---

  setTab(tab: 'data' | 'report' | 'model' | 'consolidate') {
    this.activeTab.set(tab);
  }

  setActiveSheet(index: number) {
    this.activeSheetIndex.set(index);
    this.currentPage.set(0); 
    this.editingCell.set(null);
    this.editorSearchTerm.set('');
  }

  updateEditorSearch(event: Event) {
    const value = (event.target as HTMLInputElement).value;
    this.editorSearchTerm.set(value);
    this.currentPage.set(0);
  }

  clearEditorSearch() {
    this.editorSearchTerm.set('');
    this.currentPage.set(0);
  }

  prevPage() {
    if (this.currentPage() > 0) this.currentPage.update(p => p - 1);
  }

  nextPage() {
    if (this.currentPage() < this.totalPages() - 1) this.currentPage.update(p => p + 1);
  }

  // CONSOLIDATION ACTIONS
  
  selectConsolidationColumn(event: any) {
      const val = event.target.value;
      this.selectedConsolidationColumn.set(val);
      this.selectedGroupKey.set(null);
      this.consolidationPage.set(0);
      this.globalSearchTerm.set('');
      this.advancedFilters.set([]);
  }

  clearConsolidationColumn() {
      this.selectedConsolidationColumn.set('');
      this.selectedGroupKey.set(null);
      this.consolidationPage.set(0);
      this.globalSearchTerm.set('');
      this.advancedFilters.set([]);
      this.serviceSearchTerm.set('');
  }
  
  updateSearchTerm(event: any) {
      this.serviceSearchTerm.set(event.target.value);
  }

  clearServiceSearch() {
      this.serviceSearchTerm.set('');
  }

  setGroupSort(order: 'alpha' | 'count') {
      this.groupSortOrder.set(order);
  }
  
  viewServiceData(group: any) {
      this.selectedGroupKey.set(group.originalName);
      this.consolidationPage.set(0);
      this.globalSearchTerm.set('');
  }

  // ADVANCED FILTERS LOGIC

  addAdvancedFilter() {
      const col = this.newFilterColumn();
      const val1 = this.newFilterValue();
      const val2 = this.newFilterValue2();
      const op = this.newFilterOperator();

      if (!col) return;

      let finalValue = val1;
      
      // Combine values for ranges
      if (op === 'range_num' || op === 'range_date') {
          if (!val1 || !val2) return; // Need both
          finalValue = `${val1}|${val2}`;
      } else {
          if (!val1) return;
      }

      this.advancedFilters.update(current => [
          ...current,
          {
              id: Date.now(),
              column: col,
              operator: op,
              value: finalValue
          }
      ]);
      
      // Reset inputs
      this.newFilterValue.set('');
      this.newFilterValue2.set('');
      this.consolidationPage.set(0);
  }

  removeAdvancedFilter(id: number) {
      this.advancedFilters.update(current => current.filter(f => f.id !== id));
      this.consolidationPage.set(0);
  }

  clearAllFilters() {
      this.advancedFilters.set([]);
      this.globalSearchTerm.set('');
      this.consolidationPage.set(0);
  }

  updateGlobalSearch(event: any) {
      const val = event.target.value;
      this.globalSearchTerm.set(val);
      this.consolidationPage.set(0);
  }
  
  clearGlobalSearch() {
      this.globalSearchTerm.set('');
  }

  prevConsolidationPage() {
      if (this.consolidationPage() > 0) this.consolidationPage.update(p => p - 1);
  }

  nextConsolidationPage() {
      if (this.consolidationPage() < this.totalConsolidatedPages() - 1) this.consolidationPage.update(p => p + 1);
  }

  // Helper for highlighting text matches
  highlightMatch(text: any): SafeHtml {
      if (text === null || text === undefined) return '';
      const str = String(text);
      const term = this.globalSearchTerm();
      if (!term || term.length < 2) return str;
      
      // Normalize for matching but keep original structure for display
      const normalize = (s:string) => s.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
      const normStr = normalize(str);
      const tokens = term.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").split(' ').filter(t => t.trim());

      // Simple highlighting strategy: check if any token is present
      if (tokens.some(t => normStr.includes(t))) {
         return this.sanitizer.bypassSecurityTrustHtml(
             `<span class="bg-yellow-200 text-slate-900 font-semibold px-0.5 rounded">${str}</span>`
         );
      }
      return str;
  }

  // CELL EDITING
  
  editCell(rowIndex: number, colKey: string) {
    this.editingCell.set({ rowIndex, colKey });
    setTimeout(() => {
      const input = document.getElementById(`cell-${rowIndex}-${colKey}`);
      if (input) input.focus();
    }, 50);
  }

  updateCell(rowIndex: number, colKey: string, event: any) {
    const newValue = event.target.value;
    const sheetIdx = this.activeSheetIndex();
    const sheet = this.sheets()[sheetIdx];
    // Find the original row object, regardless of filtering
    const originalRow = this.filteredSheetData()[this.currentPage() * this.pageSize() + rowIndex];
    if (!originalRow) return;

    const oldValue = originalRow[colKey];

    if (newValue !== oldValue) {
      // Find the true index in the original, unfiltered array
      const originalRowIndex = sheet.data.findIndex(r => r === originalRow);
      if (originalRowIndex === -1) return;

      this.pendingAction.set({
        type: 'edit_cell',
        sheetIndex: sheetIdx,
        rowIndex: originalRowIndex,
        colKey: colKey,
        oldValue: oldValue,
        newValue: newValue
      });
      this.showBatchModal.set(true);
      this.selectedBatchSheets.set(new Set([sheet.name]));
    } else {
      this.editingCell.set(null);
    }
  }

  cancelEdit() {
    this.editingCell.set(null);
  }

  // Helper for delete modal preview
  getRowPreview(rowData: any): string {
    if (!rowData) return 'Fila vacía.';
    return Object.values(rowData).slice(0, 5).join(' | ');
  }

  // ROW / COL DELETION

  deleteRow(rowData: any) {
      const sheetIndex = this.activeSheetIndex();
      const sheet = this.sheets()[sheetIndex];
      
      // Find the true index in the original, unfiltered array.
      const rowIndex = sheet.data.findIndex(r => r === rowData);
      if (rowIndex === -1) return; // Row not found, should not happen.

      this.pendingAction.set({
          type: 'delete_row',
          sheetIndex: sheetIndex,
          rowIndex: rowIndex,
          rowData: rowData
      });
      this.showBatchModal.set(true);
      this.selectedBatchSheets.set(new Set([sheet.name]));
  }

  deleteColumn(colKey: string) {
      const sheetIdx = this.activeSheetIndex();
      const sheet = this.sheets()[sheetIdx];
      this.pendingAction.set({
          type: 'delete_column',
          sheetIndex: sheetIdx,
          colKey: colKey
      });
      this.toggleHeaderMenu(null);
      this.showBatchModal.set(true);
      this.selectedBatchSheets.set(new Set([sheet.name]));
  }

  renameColumn(colKey: string) {
      const sheetIdx = this.activeSheetIndex();
      const sheet = this.sheets()[sheetIdx];
      this.renameInput.set(colKey); 
      this.pendingAction.set({
          type: 'rename_column',
          sheetIndex: sheetIdx,
          colKey: colKey
      });
      this.toggleHeaderMenu(null);
      this.showBatchModal.set(true);
      this.selectedBatchSheets.set(new Set([sheet.name]));
  }

  // BATCH EXECUTION

  toggleBatchSheet(sheetName: string) {
      this.selectedBatchSheets.update(current => {
          const next = new Set(current);
          if (next.has(sheetName)) {
              next.delete(sheetName);
          } else {
              next.add(sheetName);
          }
          return next;
      });
  }

  applyBatchAction(scope: 'single' | 'all' | 'specific') {
      if (scope === 'specific') {
          this.showSheetSelector.set(true);
          return;
      }
      
      const currentSheetName = this.sheets()[this.activeSheetIndex()].name;
      const targetSheets = scope === 'single' 
          ? [currentSheetName]
          : this.sheets().map(s => s.name);
      
      this.executeBatchAction(targetSheets);
  }

  confirmSpecificBatch() {
      this.executeBatchAction(Array.from(this.selectedBatchSheets()));
  }

  closeBatchModal() {
      this.showBatchModal.set(false);
      this.pendingAction.set(null);
      this.editingCell.set(null);
      this.showSheetSelector.set(false);
  }

  async executeBatchAction(targetSheetNames: string[]) {
      this.isProcessing.set(true);
      const action = this.pendingAction();
      if (!action) return;

      await new Promise(r => setTimeout(r, 50));

      try {
        this.sheets.update(sheets => {
            return sheets.map(sheet => {
                if (!targetSheetNames.includes(sheet.name)) return sheet;
                
                // Deep Copy Sheet to ensure immutability
                const newSheet = { ...sheet };
                newSheet.headers = [...sheet.headers];
                newSheet.data = [...sheet.data];

                if (action.type === 'edit_cell') {
                    const normalize = (s:string) => s.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
                    const targetCol = newSheet.headers.find(h => normalize(h) === normalize(action.colKey!));
                    
                    if (targetCol) {
                        newSheet.data = newSheet.data.map((row, idx) => {
                             if (newSheet.name === sheets[action.sheetIndex].name && idx === action.rowIndex) {
                                 return { ...row, [targetCol]: action.newValue };
                             } else if (String(row[targetCol]) === String(action.oldValue)) {
                                 return { ...row, [targetCol]: action.newValue };
                             }
                             return row;
                        });
                    }
                }
                
                else if (action.type === 'delete_row') {
                    // Check if it is a single-sheet action on the original sheet
                    if (sheet.name === sheets[action.sheetIndex].name && targetSheetNames.length === 1) {
                        // Perform an immutable, positional delete for the single row.
                        newSheet.data = newSheet.data.filter((_, index) => index !== action.rowIndex!);
                        newSheet.cleanedRowCount = newSheet.data.length;
                    } else {
                        // For multi-sheet actions, perform a content-based deletion.
                        const originalRowData = action.rowData;
                        if (originalRowData) {
                            const originalKeys = Object.keys(originalRowData);
                            newSheet.data = newSheet.data.filter(row => {
                                const rowKeys = Object.keys(row);
                                if (originalKeys.length !== rowKeys.length) {
                                    return true; // Keep row, different shape
                                }
                                // Return true (keep row) if any value is different.
                                return !originalKeys.every(key => row[key] === originalRowData[key]);
                            });
                            newSheet.cleanedRowCount = newSheet.data.length;
                        }
                    }
                }

                else if (action.type === 'delete_column') {
                    const normalize = (s:string) => s.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
                    const targetCol = newSheet.headers.find(h => normalize(h) === normalize(action.colKey!));
                    if (targetCol) {
                        newSheet.headers = newSheet.headers.filter(h => h !== targetCol);
                        newSheet.data = newSheet.data.map(row => {
                            const newRow = { ...row };
                            delete newRow[targetCol];
                            return newRow;
                        });
                    }
                }

                else if (action.type === 'rename_column') {
                    const oldName = action.colKey!;
                    const newName = this.renameInput(); 

                    if (newName && newName.trim() !== '') {
                        const normalize = (s:string) => s.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
                        const targetCol = newSheet.headers.find(h => normalize(h) === normalize(oldName));
                        
                        if (targetCol) {
                             let safeNewName = newName.trim();
                             if (newSheet.headers.includes(safeNewName) && safeNewName !== targetCol) {
                                 safeNewName = safeNewName + '_2';
                             }

                             const hIndex = newSheet.headers.indexOf(targetCol);
                             if (hIndex > -1) {
                                // CRITICAL FIX: Ensure array modification is on the new instance
                                newSheet.headers[hIndex] = safeNewName;
                             }

                             newSheet.data = newSheet.data.map(row => {
                                 const newRow: any = {};
                                 Object.keys(row).forEach(key => {
                                     if (key === targetCol) {
                                         newRow[safeNewName] = row[key];
                                     } else {
                                         newRow[key] = row[key];
                                     }
                                 });
                                 return newRow;
                             });
                        }
                    }
                }

                return newSheet;
            });
        });
      } catch (err) {
        console.error(err);
        alert('Error al aplicar cambios masivos.');
      } finally {
        this.isProcessing.set(false);
        this.closeBatchModal();
      }
  }

  // --- ANALYSIS & FORMULAS METHODS ---

  openAnalysisModal() {
      this.showAnalysisModal.set(true);
      if (this.currentSheet()?.headers.length) {
          this.selectedAnalysisCol.set(this.currentSheet()!.headers[0]);
          this.calculateStats();
      }
  }

  closeAnalysisModal() {
      this.showAnalysisModal.set(false);
      this.currentStats.set(null);
  }

  changeAnalysisCol(col: string) {
      this.selectedAnalysisCol.set(col);
      this.calculateStats();
  }

  calculateStats() {
      const col = this.selectedAnalysisCol();
      const sheet = this.currentSheet();
      if (!sheet || !col) return;

      const stats: ColumnStats = {
          count: sheet.data.length,
          empty: 0,
          unique: 0,
          type: 'text'
      };

      const values: any[] = [];
      const numericValues: number[] = [];

      sheet.data.forEach(row => {
          const val = row[col];
          if (val === null || val === undefined || val === '') {
              stats.empty++;
          } else {
              values.push(val);
              const num = Number(val);
              if (!isNaN(num) && String(val).trim() !== '') {
                  numericValues.push(num);
              }
          }
      });

      stats.unique = new Set(values).size;
      
      // Heuristic Type Detection
      if (numericValues.length > values.length * 0.8) {
          stats.type = 'number';
          if (numericValues.length > 0) {
              stats.sum = numericValues.reduce((a, b) => a + b, 0);
              stats.avg = stats.sum / numericValues.length;
              stats.min = Math.min(...numericValues);
              stats.max = Math.max(...numericValues);
          }
      } else {
          // Check for date
          const isDate = values.slice(0, 10).every(v => !isNaN(Date.parse(v)) || (typeof v === 'string' && v.includes('/')));
          if (isDate && values.length > 0) stats.type = 'date';
      }

      this.currentStats.set(stats);
  }

  async applyMathFormula() {
      const name = this.formulaResultName().trim();
      const colA = this.formulaColA();
      const op = this.formulaOp();
      const colB = this.formulaColB();
      const useConst = this.formulaUseConstant();
      const constantVal = parseFloat(this.formulaConstant());

      if (!name || !colA) {
          alert("Debe completar los campos obligatorios.");
          return;
      }

      if (this.currentSheet()?.headers.includes(name)) {
          if (!confirm(`La columna "${name}" ya existe. ¿Sobrescribir?`)) return;
      }

      this.isProcessing.set(true);
      await new Promise(r => setTimeout(r, 50));

      try {
          const idx = this.activeSheetIndex();
          this.sheets.update(sheets => {
              const sheet = { ...sheets[idx] };
              // Deep copy headers
              sheet.headers = [...sheet.headers];
              if (!sheet.headers.includes(name)) {
                  sheet.headers.push(name);
              }

              sheet.data = sheet.data.map(row => {
                  const valA = parseFloat(row[colA]) || 0;
                  let valB = 0;
                  
                  if (useConst) {
                      valB = isNaN(constantVal) ? 0 : constantVal;
                  } else if (colB) {
                      valB = parseFloat(row[colB]) || 0;
                  }

                  let result = 0;
                  switch (op) {
                      case '+': result = valA + valB; break;
                      case '-': result = valA - valB; break;
                      case '*': result = valA * valB; break;
                      case '/': result = valB !== 0 ? valA / valB : 0; break;
                  }
                  
                  // Round to 2 decimals for cleanliness
                  result = Math.round(result * 100) / 100;

                  return { ...row, [name]: result };
              });
              
              const newSheets = [...sheets];
              newSheets[idx] = sheet;
              return newSheets;
          });
          
          alert("Columna calculada creada con éxito.");
          this.closeAnalysisModal();
      } catch (e) {
          console.error(e);
          alert("Error al calcular la fórmula.");
      } finally {
          this.isProcessing.set(false);
      }
  }


  // --- HEADER MENU & ETL ---

  toggleHeaderMenu(header: string | null) {
      this.openHeaderMenu.set(header);
  }

  async sanitizeHeaders() {
      if(!confirm("Esto normalizará todos los encabezados a formato 'snake_case'. ¿Continuar?")) return;
      this.isProcessing.set(true);
      await new Promise(r => setTimeout(r, 100));

      try {
        this.sheets.update(currentSheets => {
            return currentSheets.map(sheet => {
                const newSheet = { ...sheet };
                
                const mapOldNew: {[key:string]: string} = {};
                const newHeaders: string[] = [];
                const count: {[key:string]: number} = {};

                newSheet.headers.forEach(h => {
                    let clean = h.trim().toLowerCase()
                        .normalize("NFD").replace(/[\u0300-\u036f]/g, "") 
                        .replace(/[^a-z0-9]/g, '_')
                        .replace(/_+/g, '_');
                    
                    if (clean.endsWith('_')) clean = clean.slice(0, -1);
                    if (clean.startsWith('_')) clean = clean.slice(1);
                    if (!clean) clean = 'col';

                    if (count[clean]) {
                        count[clean]++;
                        clean = `${clean}_${count[clean]}`;
                    } else {
                        count[clean] = 1;
                    }
                    
                    mapOldNew[h] = clean;
                    newHeaders.push(clean);
                });

                newSheet.headers = newHeaders;
                newSheet.data = newSheet.data.map(row => {
                    const newRow: any = {};
                    Object.keys(row).forEach(k => {
                        if (Object.prototype.hasOwnProperty.call(mapOldNew, k)) {
                            newRow[mapOldNew[k]] = row[k];
                        } else {
                            newRow[k] = row[k];
                        }
                    });
                    return newRow;
                });

                return newSheet;
            });
        });
        alert('Encabezados normalizados correctamente.');
      } catch (e) {
          console.error(e);
          alert('Error al normalizar encabezados.');
      } finally {
        this.isProcessing.set(false);
        this.toggleHeaderMenu(null);
      }
  }

  detectDataType(header: string): 'text' | 'number' | 'date' {
      const sheet = this.currentSheet();
      if (!sheet || sheet.data.length === 0) return 'text';
      
      let numberCount = 0;
      let dateCount = 0;
      let sampleCount = 0;

      for (let i = 0; i < Math.min(sheet.data.length, 20); i++) {
          const val = sheet.data[i][header];
          if (val === null || val === undefined || val === '') continue;
          sampleCount++;
          
          if (!isNaN(Number(val))) {
             if (Number(val) > 20000 && Number(val) < 60000 && header.toLowerCase().includes('fecha')) {
                 dateCount++;
             } else {
                 numberCount++;
             }
          } else if (String(val).includes('/') || String(val).includes('-')) {
             if (!isNaN(Date.parse(String(val)))) dateCount++;
          }
      }

      if (sampleCount === 0) return 'text';
      if (dateCount > sampleCount * 0.5) return 'date';
      if (numberCount > sampleCount * 0.8) return 'number';
      return 'text';
  }

  async removeAccents(header: string) {
      await this.transformColumn(header, 'accent');
  }

  async transformToNumber(header: string) {
      this.isProcessing.set(true);
      await new Promise(r => setTimeout(r, 50));
      this.transformData(header, (val) => {
          if (val === null) return null;
          const clean = String(val).replace(/[^0-9.-]/g, '');
          const num = parseFloat(clean);
          return isNaN(num) ? null : num;
      });
      this.isProcessing.set(false);
      this.toggleHeaderMenu(null);
  }

  async transformToDate(header: string) {
      this.isProcessing.set(true);
      await new Promise(r => setTimeout(r, 50));
      this.transformData(header, (val) => {
          if (val === null) return null;
          if (typeof val === 'number' && val > 20000) {
             const date = new Date(Math.round((val - 25569)*86400*1000));
             return date.toISOString().split('T')[0];
          }
          const d = new Date(String(val));
          return isNaN(d.getTime()) ? val : d.toISOString().split('T')[0];
      });
      this.isProcessing.set(false);
      this.toggleHeaderMenu(null);
  }

  async transformColumn(header: string, type: 'upper' | 'lower' | 'trim' | 'accent') {
      this.isProcessing.set(true);
      await new Promise(r => setTimeout(r, 50));
      
      this.transformData(header, (val) => {
          if (val === null || val === undefined) return val;
          const str = String(val);
          switch (type) {
              case 'upper': return str.toUpperCase();
              case 'lower': return str.toLowerCase();
              case 'trim': return str.trim();
              case 'accent': return str.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
          }
      });
      
      this.isProcessing.set(false);
      this.toggleHeaderMenu(null);
  }

  private transformData(header: string, fn: (val: any) => any) {
      const sheetIdx = this.activeSheetIndex();
      this.sheets.update(sheets => {
          const sheet = { ...sheets[sheetIdx] };
          sheet.data = sheet.data.map(row => ({
              ...row,
              [header]: fn(row[header])
          }));
          const newSheets = [...sheets];
          newSheets[sheetIdx] = sheet;
          return newSheets;
      });
  }

  removeRowsWithNulls() {
      if (!confirm("Se eliminarán filas con campos vacíos. ¿Continuar?")) return;
      const idx = this.activeSheetIndex();
      this.sheets.update(s => {
          const sheet = { ...s[idx] };
          sheet.data = sheet.data.filter(row => {
              return Object.values(row).every(v => v !== null && v !== undefined && v !== '');
          });
          sheet.cleanedRowCount = sheet.data.length;
          const newS = [...s];
          newS[idx] = sheet;
          return newS;
      });
  }

  fillEmptyCells() {
      const idx = this.activeSheetIndex();
      this.sheets.update(s => {
          const sheet = { ...s[idx] };
          sheet.data = sheet.data.map(row => {
              const newRow = { ...row };
              sheet.headers.forEach(h => {
                  if (newRow[h] === null || newRow[h] === undefined || newRow[h] === '') {
                      newRow[h] = 'Sin Dato';
                  }
              });
              return newRow;
          });
          const newS = [...s];
          newS[idx] = sheet;
          return newS;
      });
  }


  // --- EXPORTS ---

  downloadCleanedData() {
    this.excelService.exportDataToExcel(this.sheets(), this.fileName());
  }
  
  downloadCurrentService() {
      const rows = this.currentConsolidatedRows();
      if (rows.length === 0) return;
      const name = this.selectedGroupKey() || (this.globalSearchTerm() ? `Busqueda_${this.globalSearchTerm()}` : 'Datos');
      
      const tempSheet: SheetData = {
          name: name.substring(0, 30),
          data: rows,
          headers: Object.keys(rows[0]),
          originalRowCount: rows.length,
          cleanedRowCount: rows.length
      };
      
      this.excelService.exportDataToExcel([tempSheet], `Export_${name}.xlsx`);
  }

  downloadConsolidatedExcel() {
    const data = this.derivedConsolidatedData();
    if (data) {
      this.excelService.exportConsolidatedData(data, this.fileName());
    }
  }

  async downloadReport() {
    this.isProcessing.set(true);
    await new Promise(r => setTimeout(r, 50)); 

    try {
        const rawHtml = this.analysisHtml();
        if (!rawHtml) {
             alert("El reporte aún se está generando en segundo plano. Intenta en unos segundos.");
             return;
        }

        const contentParts: string[] = [];
        contentParts.push('<br><hr><br><h1>ANEXO: DATOS COMPLETOS DE LA BASE DE DATOS</h1>');

        this.sheets().forEach(sheet => {
            contentParts.push(`<h2 style="color:#2E4053; margin-top:30px;">Hoja: ${sheet.name}</h2>`);
            contentParts.push(`<table border="1" style="border-collapse:collapse; width:100%; font-family:Arial, sans-serif; font-size:10px;">`);
            
            contentParts.push(`<tr style="background-color:#f2f2f2;">`);
            sheet.headers.forEach(h => {
                contentParts.push(`<th style="padding:4px; text-align:left;">${h}</th>`);
            });
            contentParts.push(`</tr>`);

            const rowStrings = sheet.data.map(row => {
               let str = `<tr>`;
               sheet.headers.forEach(h => {
                   const val = row[h] !== null && row[h] !== undefined ? row[h] : '';
                   str += `<td style="padding:4px;">${val}</td>`;
               });
               str += `</tr>`;
               return str;
            });
            
            contentParts.push(rowStrings.join(''));
            contentParts.push(`</table>`);
        });

        const appendixHtml = contentParts.join('');

        const fullContent = `
          <html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>
          <head><meta charset='utf-8'><title>Reporte</title></head>
          <body>
            ${rawHtml}
            ${appendixHtml}
          </body>
          </html>
        `;

        const blob = new Blob(['\ufeff', fullContent], {
          type: 'application/msword'
        });
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = `Reporte_Auditoria_${this.fileName()}.doc`;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);

    } catch (e) {
        console.error(e);
        alert("Error al generar el reporte.");
    } finally {
        this.isProcessing.set(false);
    }
  }

  async renderMermaid() {
    if (!this.mermaidCode()) return;
    try {
      this.mermaidError.set(null);
      await new Promise(r => setTimeout(r, 100)); 
      const { svg } = await mermaid.render('mermaid-svg-' + Date.now(), this.mermaidCode());
      this.mermaidSvg.set(this.sanitizer.bypassSecurityTrustHtml(svg));
    } catch (e: any) {
      console.error('Mermaid render error', e);
      this.mermaidError.set('Error de sintaxis en el diagrama. Intente "Regenerar".');
    }
  }

  regenerateModel() {
     this.mermaidSvg.set(null);
     this.mermaidCode.set('');
     // Re-trigger analysis just for model
     const sampleData = this.sheets().slice(0, 3).map(s => ({...s, data: s.data.slice(0, 5)}));
     this.geminiService.generateDatabaseModel(sampleData).then(code => {
         this.mermaidCode.set(code);
         this.renderMermaid();
     });
  }

  downloadModelImage() {
    const container = document.querySelector('.mermaid-container-inner');
    if (!container) return;
    
    const svg = container.querySelector('svg');
    if (!svg) return;

    const serializer = new XMLSerializer();
    let source = serializer.serializeToString(svg);

    if(!source.match(/^<svg[^>]+xmlns="http\:\/\/www\.w3\.org\/2000\/svg"/)){
        source = source.replace(/^<svg/, '<svg xmlns="http://www.w3.org/2000/svg"');
    }
    if(!source.match(/^<svg[^>]+"http\:\/\/www\.w3\.org\/1999\/xlink"/)){
        source = source.replace(/^<svg/, '<svg xmlns:xlink="http://www.w3.org/1999/xlink"');
    }

    const canvas = document.createElement("canvas");
    const bbox = svg.getBoundingClientRect();
    canvas.width = bbox.width * 2; 
    canvas.height = bbox.height * 2;
    const ctx = canvas.getContext("2d");
    if (!ctx) return;

    ctx.fillStyle = "white";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.scale(2, 2);

    const img = new Image();
    img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(source);
    
    img.onload = () => {
        ctx.drawImage(img, 0, 0);
        const png = canvas.toDataURL("image/png");
        const a = document.createElement("a");
        a.download = `Modelo_ER_${this.fileName()}.png`;
        a.href = png;
        a.click();
    };
  }

  zoomIn() { this.zoomLevel.update(z => z + 0.1); }
  zoomOut() { this.zoomLevel.update(z => Math.max(0.5, z - 0.1)); }
  resetZoom() { this.zoomLevel.set(1); }


  // --- POWER BI INTEGRATION ---

  openPowerBIModal() {
      this.showPowerBIModal.set(true);
  }

  closePowerBIModal() {
      this.showPowerBIModal.set(false);
  }

  downloadJSONForPowerBI() {
      this.excelService.exportDataToJson(this.sheets(), this.fileName());
  }

  async copyToClipboardForPowerBI() {
      const sheet = this.currentSheet();
      if (!sheet || sheet.data.length === 0) {
          alert("No hay datos para copiar.");
          return;
      }

      if (sheet.data.length > 5000) {
          alert("Demasiados datos para el portapapeles (>5000 filas). Por favor usa la opción 'Exportar JSON'.");
          return;
      }

      // Convert to TSV (Tab Separated Values) which Excel/Power BI Paste accepts
      const headers = sheet.headers.join('\t');
      const rows = sheet.data.map(row => {
          return sheet.headers.map(h => {
              const val = row[h];
              if (val === null || val === undefined) return '';
              return String(val).replace(/\t/g, ' ').replace(/\n/g, ' ');
          }).join('\t');
      }).join('\n');

      const clipboardText = headers + '\n' + rows;

      try {
          await navigator.clipboard.writeText(clipboardText);
          alert("Datos copiados al portapapeles.\n\nEn Power BI Desktop:\n1. Ve a Inicio > Especificar Datos (Enter Data)\n2. Pega (Ctrl+V)");
      } catch (e) {
          console.error(e);
          alert("Error al copiar al portapapeles. El navegador puede haberlo bloqueado.");
      }
  }

}