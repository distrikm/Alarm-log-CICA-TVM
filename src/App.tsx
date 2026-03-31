/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useCallback } from 'react';
import Papa from 'papaparse';
import ExcelJS from 'exceljs';
import { 
  Upload, 
  FileText, 
  ArrowRight, 
  CheckCircle2, 
  Download, 
  Trash2, 
  Search,
  ArrowUpDown,
  Plus,
  Minus,
  Edit3
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { cn } from './lib/utils';

interface CSVRow {
  [key: string]: string;
}

interface ComparisonResult {
  added: CSVRow[];
  removed: CSVRow[];
  modified: {
    alarme: string;
    changes: {
      column: string;
      oldValue: string;
      newValue: string;
    }[];
    fullRow: CSVRow;
  }[];
  identical: CSVRow[];
  allColumns: string[];
}

export default function App() {
  const [file1, setFile1] = useState<{ name: string; data: CSVRow[] } | null>(null);
  const [file2, setFile2] = useState<{ name: string; data: CSVRow[] } | null>(null);
  const [result, setResult] = useState<ComparisonResult | null>(null);
  const [isComparing, setIsComparing] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [activeTab, setActiveTab] = useState<'all' | 'added' | 'removed' | 'modified'>('all');

  const parseCSV = (file: File): Promise<CSVRow[]> => {
    return new Promise((resolve, reject) => {
      Papa.parse(file, {
        header: true,
        skipEmptyLines: true,
        complete: (results) => {
          resolve(results.data as CSVRow[]);
        },
        error: (error) => {
          reject(error);
        }
      });
    });
  };

  const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>, fileNum: 1 | 2) => {
    const file = event.target.files?.[0];
    if (!file) return;

    try {
      const data = await parseCSV(file);
      // Sort by "alarme" and "description"
      const sortedData = [...data].sort((a, b) => {
        const alA = (a['alarme'] || a['Alarme'] || a['equipement'] || a['Equipement'] || '').toString().toLowerCase();
        const alB = (b['alarme'] || b['Alarme'] || b['equipement'] || b['Equipement'] || '').toString().toLowerCase();
        
        if (alA !== alB) {
          return alA.localeCompare(alB, undefined, { numeric: true, sensitivity: 'base' });
        }
        
        const descA = (a['description'] || a['Description'] || '').toString().toLowerCase();
        const descB = (b['description'] || b['Description'] || '').toString().toLowerCase();
        return descA.localeCompare(descB);
      });

      if (fileNum === 1) {
        setFile1({ name: file.name, data: sortedData });
      } else {
        setFile2({ name: file.name, data: sortedData });
      }
      setResult(null);
    } catch (error) {
      console.error("Error parsing CSV:", error);
      alert("Erreur lors de la lecture du fichier CSV. Vérifiez le format.");
    }
  };

  const compareFiles = useCallback(() => {
    if (!file1 || !file2) return;
    setIsComparing(true);

    setTimeout(() => {
      const data1 = file1.data;
      const data2 = file2.data;

      // Columns to ignore
      const ignoredColumns = ['datedesact', 'heuredesact', 'usagerdesact'];

      // Identify keys (case insensitive)
      const getAlarmeKey = (row: CSVRow) => 
        Object.keys(row).find(k => k.toLowerCase() === 'alarme') || 
        Object.keys(row).find(k => k.toLowerCase() === 'equipement') || 
        'alarme';
      
      const getDescriptionKey = (row: CSVRow) =>
        Object.keys(row).find(k => k.toLowerCase() === 'description') || 
        'description';

      const getCompositeKey = (row: CSVRow) => {
        const aKey = getAlarmeKey(row);
        const dKey = getDescriptionKey(row);
        const aVal = (row[aKey] || '').toString().toLowerCase().trim();
        const dVal = (row[dKey] || '').toString().toLowerCase().trim();
        return `${aVal}|${dVal}`;
      };
      
      const key1 = getAlarmeKey(data1[0] || {});
      const key2 = getAlarmeKey(data2[0] || {});
      const descKey1 = getDescriptionKey(data1[0] || {});
      const descKey2 = getDescriptionKey(data2[0] || {});

      const map1 = new Map<string, CSVRow>();
      data1.forEach(row => {
        const val = getCompositeKey(row);
        if (val) map1.set(val, row);
      });

      const map2 = new Map<string, CSVRow>();
      data2.forEach(row => {
        const val = getCompositeKey(row);
        if (val) map2.set(val, row);
      });

      const allColumns = Array.from(new Set([
        ...Object.keys(data1[0] || {}),
        ...Object.keys(data2[0] || {})
      ])).filter(col => !ignoredColumns.includes(col.toLowerCase()));

      const added: CSVRow[] = [];
      const removed: CSVRow[] = [];
      const modified: ComparisonResult['modified'] = [];
      const identical: CSVRow[] = [];

      // Check for removed and modified
      data1.forEach(row1 => {
        const compositeKey = getCompositeKey(row1);
        if (!compositeKey) return;

        const row2 = map2.get(compositeKey);

        if (!row2) {
          removed.push(row1);
        } else {
          const changes: { column: string; oldValue: string; newValue: string }[] = [];
          allColumns.forEach(col => {
            const lowerCol = col.toLowerCase();
            if (lowerCol === 'alarme' || lowerCol === 'equipement' || lowerCol === 'description') return;
            const val1 = row1[col] || '';
            const val2 = row2[col] || '';
            if (val1 !== val2) {
              changes.push({ column: col, oldValue: val1, newValue: val2 });
            }
          });

          if (changes.length > 0) {
            modified.push({
              alarme: row1[key1] || '',
              changes,
              fullRow: row2
            });
          } else {
            identical.push(row1);
          }
        }
      });

      // Check for added
      data2.forEach(row2 => {
        const compositeKey = getCompositeKey(row2);
        if (compositeKey && !map1.has(compositeKey)) {
          added.push(row2);
        }
      });

      setResult({ added, removed, modified, identical, allColumns });
      setIsComparing(false);
    }, 500);
  }, [file1, file2]);

  const exportToExcel = async () => {
    if (!result) return;

    const workbook = new ExcelJS.Workbook();
    
    // Sheet for summary/differences
    const wsDiff = workbook.addWorksheet("Différences");
    
    // Header
    const headerRow = wsDiff.addRow(['État', 'Alarme', 'Détails / Colonne', 'Ancienne Valeur', 'Nouvelle Valeur']);
    headerRow.font = { bold: true };
    headerRow.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE5E7EB' }
    };

    // Removed
    result.removed.forEach(r => {
      const row = wsDiff.addRow(['Retiré', r['alarme'] || r['Alarme'] || r['equipement'] || r['Equipement'] || '', 'Alarme aquittée', '', '']);
      row.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } }; // Light red
      row.getCell(1).font = { color: { argb: 'FF991B1B' }, bold: true };
    });

    // Added
    result.added.forEach(r => {
      const row = wsDiff.addRow(['Nouveau', r['alarme'] || r['Alarme'] || r['equipement'] || r['Equipement'] || '', 'Nouvelle alarme', '', '']);
      row.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } }; // Light green
      row.getCell(1).font = { color: { argb: 'FF166534' }, bold: true };
    });

    // Modified
    result.modified.forEach(m => {
      m.changes.forEach(c => {
        const row = wsDiff.addRow(['Modifié', m.alarme, c.column, c.oldValue, c.newValue]);
        row.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } }; // Light yellow
        row.getCell(1).font = { color: { argb: 'FF92400E' }, bold: true };
      });
    });

    wsDiff.columns.forEach(col => {
      col.width = 20;
    });

    // Full result sheet
    const wsFull = workbook.addWorksheet("Rapport Complet");
    const fullHeader = wsFull.addRow(['État', ...result.allColumns]);
    fullHeader.font = { bold: true };
    fullHeader.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE5E7EB' }
    };

    result.removed.forEach(r => {
      const row = wsFull.addRow(['Retiré', ...result.allColumns.map(c => r[c] || '')]);
      row.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
      row.getCell(1).font = { color: { argb: 'FF991B1B' }, bold: true };
    });

    result.added.forEach(r => {
      const row = wsFull.addRow(['Nouveau', ...result.allColumns.map(c => r[c] || '')]);
      row.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
      row.getCell(1).font = { color: { argb: 'FF166534' }, bold: true };
    });

    result.modified.forEach(m => {
      const row = wsFull.addRow(['Modifié', ...result.allColumns.map(c => m.fullRow[c] || '')]);
      row.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
      row.getCell(1).font = { color: { argb: 'FF92400E' }, bold: true };
    });

    result.identical.forEach(r => {
      wsFull.addRow(['Identique', ...result.allColumns.map(c => r[c] || '')]);
    });

    wsFull.columns.forEach(col => {
      col.width = 15;
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = window.URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = `comparaison_alarmes_${new Date().toISOString().split('T')[0]}.xlsx`;
    anchor.click();
    window.URL.revokeObjectURL(url);
  };

  const clearFiles = () => {
    setFile1(null);
    setFile2(null);
    setResult(null);
  };

  return (
    <div className="min-h-screen bg-slate-950 text-slate-200 font-sans selection:bg-slate-800">
      {/* Header */}
      <header className="bg-slate-900/80 backdrop-blur-md border-b border-slate-800 sticky top-0 z-10 shadow-lg">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 bg-slate-100 rounded-xl flex items-center justify-center shadow-lg shadow-yellow-500/20 border border-yellow-500/50">
              <ArrowUpDown className="text-slate-900 w-6 h-6" />
            </div>
            <div>
              <h1 className="text-lg font-bold tracking-tight text-white">
                Centre Intégré de Gestion des Alarmes TVM / <span className="text-yellow-500">CIGA-TVM</span>
              </h1>
              <p className="text-xs text-slate-400 font-medium uppercase tracking-wider">Création: <span className="text-slate-300">PLRobitaille</span></p>
            </div>
          </div>
          {result && (
            <button
              onClick={exportToExcel}
              className="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-500 text-white px-4 py-2 rounded-lg text-sm font-bold transition-all shadow-lg shadow-emerald-900/20 hover:shadow-emerald-500/20 active:scale-95 border border-emerald-500/30"
            >
              <Download size={18} />
              Exporter vers Excel
            </button>
          )}
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        {!result ? (
          <div className="space-y-8">
            {/* Upload Section */}
            <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
              {[1, 2].map((num) => (
                <div key={num} className="relative group">
                  <div className={cn(
                    "h-64 border-2 border-dashed rounded-2xl flex flex-col items-center justify-center transition-all duration-300",
                    (num === 1 ? file1 : file2) 
                      ? "border-yellow-500/50 bg-slate-900/50 shadow-inner shadow-yellow-500/5" 
                      : "border-slate-700 bg-slate-900 hover:border-yellow-500/30 hover:bg-slate-800/50"
                  )}>
                    <input
                      type="file"
                      accept=".csv"
                      onChange={(e) => handleFileUpload(e, num as 1 | 2)}
                      className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
                    />
                    {(num === 1 ? file1 : file2) ? (
                      <div className="text-center p-6">
                        <div className="w-16 h-16 bg-slate-800 rounded-full flex items-center justify-center mx-auto mb-4 border border-yellow-500/20">
                          <FileText className="text-yellow-500 w-8 h-8" />
                        </div>
                        <p className="font-bold text-white truncate max-w-[200px] mx-auto">
                          {(num === 1 ? file1 : file2)?.name}
                        </p>
                        <p className="text-sm text-yellow-500/80 font-medium mt-1">
                          {(num === 1 ? file1 : file2)?.data.length} entrées chargées
                        </p>
                      </div>
                    ) : (
                      <div className="text-center p-6">
                        <div className="w-16 h-16 bg-slate-800 rounded-full flex items-center justify-center mx-auto mb-4 group-hover:scale-110 transition-transform border border-slate-700 group-hover:border-yellow-500/30">
                          <Upload className="text-slate-500 group-hover:text-yellow-500/50 w-8 h-8" />
                        </div>
                        <p className="font-bold text-white">{num === 1 ? 'Fichier du quart précédent' : 'Fichier courant'}</p>
                        <p className="text-sm text-slate-400 mt-1">Cliquez ou glissez votre CSV ici</p>
                      </div>
                    )}
                  </div>
                  <div className="absolute -top-3 left-6 bg-slate-900 px-3 py-1 rounded-full border border-slate-700 text-[10px] font-bold uppercase tracking-widest text-slate-500 shadow-sm group-hover:border-yellow-500/30 group-hover:text-yellow-500/50 transition-colors">
                    Fichier {num}
                  </div>
                </div>
              ))}
            </div>

            {/* Action Button */}
            <div className="flex flex-col items-center gap-4">
              <button
                onClick={compareFiles}
                disabled={!file1 || !file2 || isComparing}
                className={cn(
                  "px-12 py-4 rounded-2xl font-bold text-lg transition-all flex items-center gap-3 shadow-xl",
                  (!file1 || !file2 || isComparing)
                    ? "bg-slate-800 text-slate-600 cursor-not-allowed"
                    : "bg-yellow-500 text-slate-950 hover:bg-yellow-400 hover:scale-105 active:scale-95 shadow-yellow-500/20"
                )}
              >
                {isComparing ? (
                  <>
                    <div className="w-5 h-5 border-2 border-white/30 border-t-white rounded-full animate-spin" />
                    Comparaison en cours...
                  </>
                ) : (
                  <>
                    Comparer les fichiers
                    <ArrowRight size={20} />
                  </>
                )}
              </button>
              { (file1 || file2) && (
                <button onClick={clearFiles} className="text-sm text-slate-500 hover:text-red-400 flex items-center gap-2 transition-all hover:scale-105 active:scale-95">
                  <div className="p-1.5 bg-slate-900 rounded-lg border border-slate-800 group-hover:border-red-500/30">
                    <Trash2 size={14} />
                  </div>
                  Réinitialiser
                </button>
              )}
            </div>
          </div>
        ) : (
          <div className="space-y-6">
            {/* Stats Cards */}
            <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
              {[
                { label: 'Total', count: result.added.length + result.removed.length + result.modified.length + result.identical.length, color: 'bg-slate-900 border-slate-800 text-slate-300 shadow-slate-900/50' },
                { label: 'Nouveaux', count: result.added.length, color: 'bg-green-950/30 border-green-900/50 text-green-400 shadow-green-900/20', icon: Plus },
                { label: 'Retirés', count: result.removed.length, color: 'bg-red-950/30 border-red-900/50 text-red-400 shadow-red-900/20', icon: Minus },
                { label: 'Modifiés', count: result.modified.length, color: 'bg-yellow-950/30 border-yellow-900/50 text-yellow-400 shadow-yellow-900/20', icon: Edit3 },
              ].map((stat, i) => (
                <div key={i} className={cn("p-4 rounded-2xl border shadow-xl", stat.color)}>
                  <div className="flex items-center justify-between mb-1">
                    <span className="text-xs font-bold uppercase tracking-wider opacity-70">{stat.label}</span>
                    {stat.icon && <stat.icon size={14} />}
                  </div>
                  <div className="text-2xl font-black">{stat.count}</div>
                </div>
              ))}
            </div>

            {/* Filter & Search */}
            <div className="bg-slate-900 p-4 rounded-2xl border border-slate-800 shadow-sm flex flex-col md:flex-row gap-4 items-center justify-between">
              <div className="flex bg-slate-950 p-1 rounded-xl w-full md:w-auto">
                {(['all', 'added', 'removed', 'modified'] as const).map((tab) => (
                  <button
                    key={tab}
                    onClick={() => setActiveTab(tab)}
                    className={cn(
                      "flex-1 md:flex-none px-4 py-2 rounded-lg text-xs font-bold uppercase tracking-wider transition-all",
                      activeTab === tab 
                        ? "bg-slate-800 text-yellow-500 shadow-sm" 
                        : "text-slate-500 hover:text-slate-300"
                    )}
                  >
                    {tab === 'all' ? 'Tout' : tab === 'added' ? 'Nouveaux' : tab === 'removed' ? 'Retirés' : 'Modifs'}
                  </button>
                ))}
              </div>
              <div className="relative w-full md:w-64">
                <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-500" size={16} />
                <input
                  type="text"
                  placeholder="Rechercher une alarme..."
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                  className="w-full pl-10 pr-4 py-2 bg-slate-950 border border-slate-800 rounded-xl text-sm text-white placeholder:text-slate-600 focus:outline-none focus:ring-2 focus:ring-white/10 focus:border-slate-600 transition-all"
                />
              </div>
            </div>

            {/* Results Table */}
            <div className="bg-slate-900 rounded-2xl border border-slate-800 shadow-sm overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-950/50 border-b border-slate-800">
                      <th className="px-6 py-4 text-[10px] font-bold uppercase tracking-widest text-slate-500">État</th>
                      <th className="px-6 py-4 text-[10px] font-bold uppercase tracking-widest text-slate-500">Alarme</th>
                      <th className="px-6 py-4 text-[10px] font-bold uppercase tracking-widest text-slate-500">Description</th>
                      <th className="px-6 py-4 text-[10px] font-bold uppercase tracking-widest text-slate-500">Détails des changements</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800">
                    <AnimatePresence mode="popLayout">
                      {/* Added Rows */}
                      {(activeTab === 'all' || activeTab === 'added') && result.added
                        .filter(r => {
                          const al = (r['alarme'] || r['Alarme'] || r['equipement'] || r['Equipement'] || '').toLowerCase();
                          const desc = (r['description'] || r['Description'] || '').toLowerCase();
                          const term = searchTerm.toLowerCase();
                          return al.includes(term) || desc.includes(term);
                        })
                        .map((row, i) => (
                          <motion.tr 
                            initial={{ opacity: 0, y: 10 }}
                            animate={{ opacity: 1, y: 0 }}
                            exit={{ opacity: 0, scale: 0.95 }}
                            key={`added-${i}`} 
                            className="group hover:bg-green-500/5 transition-colors"
                          >
                            <td className="px-6 py-4">
                              <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-green-900/30 text-green-400 text-[10px] font-bold uppercase tracking-wider border border-green-800/50">
                                <Plus size={10} /> Nouveau
                              </span>
                            </td>
                            <td className="px-6 py-4 font-bold text-white">{row['alarme'] || row['Alarme'] || row['equipement'] || row['Equipement']}</td>
                            <td className="px-6 py-4 text-sm text-slate-300">{row['description'] || row['Description'] || '-'}</td>
                            <td className="px-6 py-4 text-sm text-slate-500 italic">Nouvelle alarme détectée</td>
                          </motion.tr>
                        ))}

                      {/* Removed Rows */}
                      {(activeTab === 'all' || activeTab === 'removed') && result.removed
                        .filter(r => {
                          const al = (r['alarme'] || r['Alarme'] || r['equipement'] || r['Equipement'] || '').toLowerCase();
                          const desc = (r['description'] || r['Description'] || '').toLowerCase();
                          const term = searchTerm.toLowerCase();
                          return al.includes(term) || desc.includes(term);
                        })
                        .map((row, i) => (
                          <motion.tr 
                            initial={{ opacity: 0, y: 10 }}
                            animate={{ opacity: 1, y: 0 }}
                            exit={{ opacity: 0, scale: 0.95 }}
                            key={`removed-${i}`} 
                            className="group hover:bg-red-500/5 transition-colors"
                          >
                            <td className="px-6 py-4">
                              <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-red-900/30 text-red-400 text-[10px] font-bold uppercase tracking-wider border border-red-800/50">
                                <Minus size={10} /> Retiré
                              </span>
                            </td>
                            <td className="px-6 py-4 font-bold text-white">{row['alarme'] || row['Alarme'] || row['equipement'] || row['Equipement']}</td>
                            <td className="px-6 py-4 text-sm text-slate-300">{row['description'] || row['Description'] || '-'}</td>
                            <td className="px-6 py-4 text-sm text-slate-500 italic">Alarme aquittée dans le nouveau fichier</td>
                          </motion.tr>
                        ))}

                      {/* Modified Rows */}
                      {(activeTab === 'all' || activeTab === 'modified') && result.modified
                        .filter(m => {
                          const al = m.alarme.toLowerCase();
                          const desc = (m.fullRow['description'] || m.fullRow['Description'] || '').toLowerCase();
                          const term = searchTerm.toLowerCase();
                          return al.includes(term) || desc.includes(term);
                        })
                        .map((mod, i) => (
                          <motion.tr 
                            initial={{ opacity: 0, y: 10 }}
                            animate={{ opacity: 1, y: 0 }}
                            exit={{ opacity: 0, scale: 0.95 }}
                            key={`modified-${i}`} 
                            className="group hover:bg-yellow-500/5 transition-colors"
                          >
                            <td className="px-6 py-4 align-top">
                              <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-yellow-900/30 text-yellow-400 text-[10px] font-bold uppercase tracking-wider border border-yellow-800/50">
                                <Edit3 size={10} /> Modifié
                              </span>
                            </td>
                            <td className="px-6 py-4 font-bold text-white align-top">{mod.alarme}</td>
                            <td className="px-6 py-4 text-sm text-slate-300 align-top">{mod.fullRow['description'] || mod.fullRow['Description'] || '-'}</td>
                            <td className="px-6 py-4">
                              <div className="space-y-2">
                                {mod.changes.map((c, ci) => (
                                  <div key={ci} className="text-xs flex flex-wrap items-center gap-2">
                                    <span className="font-bold text-slate-500 uppercase tracking-tighter">{c.column}:</span>
                                    <span className="px-1.5 py-0.5 bg-red-950/50 text-red-400 rounded line-through decoration-red-800">{c.oldValue || '(vide)'}</span>
                                    <ArrowRight size={10} className="text-slate-600" />
                                    <span className="px-1.5 py-0.5 bg-green-950/50 text-green-400 rounded font-bold">{c.newValue || '(vide)'}</span>
                                  </div>
                                ))}
                              </div>
                            </td>
                          </motion.tr>
                        ))}
                    </AnimatePresence>
                  </tbody>
                </table>
              </div>
              
              {/* Empty State */}
              {((activeTab === 'added' && result.added.length === 0) ||
                (activeTab === 'removed' && result.removed.length === 0) ||
                (activeTab === 'modified' && result.modified.length === 0)) && (
                <div className="p-12 text-center">
                  <div className="w-16 h-16 bg-slate-950 rounded-full flex items-center justify-center mx-auto mb-4">
                    <CheckCircle2 className="text-slate-800 w-8 h-8" />
                  </div>
                  <p className="font-bold text-white">Aucune différence trouvée</p>
                  <p className="text-sm text-slate-500">Toutes les alarmes de cette catégorie sont identiques.</p>
                </div>
              )}
            </div>

            <div className="flex justify-center">
              <button 
                onClick={() => setResult(null)}
                className="text-sm font-bold text-slate-500 hover:text-slate-300 transition-colors uppercase tracking-widest"
              >
                Retourner à l'importation
              </button>
            </div>
          </div>
        )}
      </main>

      {/* Footer */}
      <footer className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-12 text-center">
        <p className="text-xs text-slate-600 font-medium uppercase tracking-widest">
          Centre Intégré de Gestion des Alarmes TVM / CIGA-TVM • Création: PLRobitaille
        </p>
      </footer>
    </div>
  );
}
