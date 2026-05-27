import React, { useState, useMemo } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import { Calendar, Download, RefreshCw, AlertCircle, CheckCircle2, History, TrendingUp, BarChart3, LayoutDashboard, Layers, FileSpreadsheet } from 'lucide-react';
import { format } from 'date-fns';
import ExcelJS from 'exceljs';
import { Analytics } from '@vercel/analytics/react';
import { DayComparison, FetchLog } from './types';

export default function App() {
  const [startDate, setStartDate] = useState(format(new Date(), 'yyyy-MM-dd'));
  const [endDate, setEndDate] = useState(format(new Date(), 'yyyy-MM-dd'));
  const [data, setData] = useState<DayComparison[]>([]);
  const [logs, setLogs] = useState<FetchLog[]>([]);
  const [loading, setLoading] = useState(false);
  const [activeTab, setActiveTab] = useState<'dashboard' | 'logs' | 'gpw-raw' | 'bondspot-raw' | 'obligacje'>('dashboard');
  const [selectedFamily, setSelectedFamily] = useState<string | null>(null);

  const fetchData = async () => {
    setLoading(true);
    setLogs([]);
    setData([]); // Clear previous data
    try {
      const response = await fetch('/api/fetch-data', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ startDate, endDate }),
      });
      const result = await response.json();
      setData(result.results || []);
      setLogs(result.logs || []);
    } catch (error) {
      setLogs(prev => [...prev, {
        timestamp: new Date().toISOString(),
        message: 'Błąd krytyczny podczas pobierania danych: ' + (error as any).message,
        type: 'error'
      }]);
    } finally {
      setLoading(false);
    }
  };

  const totals = useMemo(() => {
    return data.reduce((acc, day) => ({
      gpw: acc.gpw + day.summary.gpwTotalVolume,
      bs: acc.bs + day.summary.bondspotTotalVolume,
    }), { gpw: 0, bs: 0 });
  }, [data]);

  const gpwWinner = totals.gpw > totals.bs;

  const uniqueBonds = useMemo(() => {
    const bonds = new Set<string>();
    data.forEach(day => {
      Object.keys(day.instruments).forEach(name => bonds.add(name));
    });
    return Array.from(bonds).sort();
  }, [data]);

  const bondFamilies = useMemo(() => {
    const families = new Set<string>();
    uniqueBonds.forEach(name => {
      const match = name.match(/^[A-Z]+/);
      if (match) families.add(match[0]);
    });
    return Array.from(families).sort();
  }, [uniqueBonds]);

  const bondDetails = useMemo(() => {
    if (!selectedFamily) return null;
    
    // Group by specific bond name within the family
    const familyBonds = uniqueBonds.filter(name => name.startsWith(selectedFamily));
    const monthsPol = ['styczeń', 'luty', 'marzec', 'kwiecień', 'maj', 'czerwiec', 'lipiec', 'sierpień', 'wrzesień', 'październik', 'listopad', 'grudzień'];
    
    return familyBonds.map(bondName => {
      let totalGpwVol = 0;
      let totalBsVol = 0;
      
      const sessionsByMonth: { [key: string]: { name: string, sessions: any[] } } = {};
      
      data.forEach(day => {
        const inst = day.instruments[bondName] as any;
        const gpwVol = inst?.gpw?.volume || 0;
        const bsVol = inst?.bondspot?.volume || 0;
        
        totalGpwVol += gpwVol;
        totalBsVol += bsVol;

        const [d, m, y] = day.date.split('-').map(Number);
        const date = new Date(y, m - 1, d);
        const monthKey = `${date.getFullYear()}-${date.getMonth()}`;
        const monthName = monthsPol[date.getMonth()];
        
        if (!sessionsByMonth[monthKey]) {
          sessionsByMonth[monthKey] = {
            name: monthName,
            sessions: []
          };
        }
        
        sessionsByMonth[monthKey].sessions.push({
          day: date.getDate(),
          date: day.date,
          gpwVol,
          bsVol
        });
      });

      return {
        bondName,
        months: Object.values(sessionsByMonth),
        summary: {
          totalGpwVol,
          totalBsVol
        }
      };
    }).filter(bond => bond.months.some(m => m.sessions.some(s => s.gpwVol > 0 || s.bsVol > 0)));
  }, [data, selectedFamily, uniqueBonds]);

  const exportToExcel = async () => {
    if (data.length === 0) return;

    const workbook = new ExcelJS.Workbook();
    
    const thinBorder = {
      top: { style: 'thin' as const },
      left: { style: 'thin' as const },
      bottom: { style: 'thin' as const },
      right: { style: 'thin' as const }
    };

    const headerStyle = {
      font: { bold: true, color: { argb: 'FFFFFFFF' } },
      fill: { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FF4F46E5' } },
      alignment: { horizontal: 'center' as const, vertical: 'middle' as const },
      border: thinBorder
    };

    const sectionHeaderStyle = {
      font: { bold: true, size: 12 },
      alignment: { horizontal: 'left' as const },
    };

    // 1. Podsumowanie obrotów
    const wsSummary = workbook.addWorksheet('Podsumowanie obrotów');
    wsSummary.getCell('A1').value = `Analiza obrotu w dniach ${startDate} - ${endDate}`;
    wsSummary.getCell('A1').font = { bold: true, size: 14 };
    
    wsSummary.addRow([]);
    const instHeaderRow = wsSummary.addRow(['INSTYTUCJA', 'TOTAL VOLUME']);
    instHeaderRow.eachCell(cell => Object.assign(cell, headerStyle));
    
    const gpwTotalRow = wsSummary.addRow(['GPW TOTAL', totals.gpw]);
    gpwTotalRow.eachCell(cell => { cell.border = thinBorder; });
    gpwTotalRow.getCell(2).numFmt = '#,##0';

    const bsTotalRow = wsSummary.addRow(['BONDSPOT TOTAL', totals.bs]);
    bsTotalRow.eachCell(cell => { cell.border = thinBorder; });
    bsTotalRow.getCell(2).numFmt = '#,##0';

    wsSummary.addRow([]);
    wsSummary.addRow(['TABELA ZBIORCZA']).font = { bold: true };
    const tableHeader = wsSummary.addRow(['Data', 'Instrument', 'ISIN', 'GPW Wol.', 'GPW Trans.', 'BondSpot Wol.', 'BondSpot Trans.', 'Lider']);
    tableHeader.eachCell(cell => Object.assign(cell, headerStyle));

    data.forEach(day => {
      Object.entries(day.instruments).sort((a, b) => a[0].localeCompare(b[0])).forEach(([name, instRaw]) => {
        const inst = instRaw as any;
        const row = wsSummary.addRow([
          day.date,
          name,
          inst.isin,
          inst.gpw?.volume || 0,
          inst.gpw?.transactions || 0,
          inst.bondspot?.volume || 0,
          inst.bondspot?.transactions || 0,
          inst.winner
        ]);
        row.eachCell((cell, colNum) => {
          cell.border = thinBorder;
          if (colNum >= 4 && colNum <= 7) cell.numFmt = '#,##0';
        });
      });
    });

    wsSummary.columns = [
      { width: 15 }, { width: 25 }, { width: 20 }, { width: 15 }, { width: 15 }, { width: 15 }, { width: 15 }, { width: 10 }
    ];

    // 2. Rodziny obligacji
    bondFamilies.forEach(family => {
      const wsFamily = workbook.addWorksheet(family);
      wsFamily.getCell('A1').value = `Rodzina obligacji: ${family}`;
      wsFamily.getCell('A1').font = { bold: true, size: 12 };
      wsFamily.getCell('A2').value = `Okres: ${startDate} - ${endDate}`;
      
      const familyBonds = uniqueBonds.filter(name => name.startsWith(family));

      familyBonds.forEach((bondName, bondIdx) => {
        let bondGpwTotal = 0;
        let bondBsTotal = 0;
        const colStart = bondIdx * 4 + 1; // 1-indexed for exceljs
        
        let currentRow = 4;
        const nameCell = wsFamily.getCell(currentRow++, colStart);
        nameCell.value = `OBLIGACJA: ${bondName}`;
        nameCell.font = { bold: true };
        nameCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
        nameCell.border = thinBorder;
        wsFamily.mergeCells(currentRow-1, colStart, currentRow-1, colStart + 2);

        const subHeader = wsFamily.getRow(currentRow++);
        const h1 = subHeader.getCell(colStart);   h1.value = 'Data sesji';   Object.assign(h1, headerStyle);
        const h2 = subHeader.getCell(colStart+1); h2.value = 'GPW Wol.';     Object.assign(h2, headerStyle);
        const h3 = subHeader.getCell(colStart+2); h3.value = 'Bondspot Wol.'; Object.assign(h3, headerStyle);

        const sessions = data.map(day => {
          const inst = day.instruments[bondName] as any;
          const gpwVol = inst?.gpw?.volume || 0;
          const bsVol = inst?.bondspot?.volume || 0;
          bondGpwTotal += gpwVol;
          bondBsTotal += bsVol;
          return { date: day.date, gpwVol, bsVol };
        }).filter(s => s.gpwVol > 0 || s.bsVol > 0);

        sessions.forEach(s => {
          const row = wsFamily.getRow(currentRow++);
          const c1 = row.getCell(colStart);   c1.value = s.date;   c1.border = thinBorder;
          const c2 = row.getCell(colStart+1); c2.value = s.gpwVol; c2.border = thinBorder; c2.numFmt = '#,##0';
          const c3 = row.getCell(colStart+2); c3.value = s.bsVol;  c3.border = thinBorder; c3.numFmt = '#,##0';
        });

        const footerRow = wsFamily.getRow(currentRow++);
        const f1 = footerRow.getCell(colStart);   f1.value = 'SUMA';        f1.border = thinBorder; f1.font = { bold: true };
        const f2 = footerRow.getCell(colStart+1); f2.value = bondGpwTotal; f2.border = thinBorder; f2.font = { bold: true }; f2.numFmt = '#,##0';
        const f3 = footerRow.getCell(colStart+2); f3.value = bondBsTotal;  f3.border = thinBorder; f3.font = { bold: true }; f3.numFmt = '#,##0';
      });

      // Auto-width
      wsFamily.columns.forEach(col => col.width = 15);
    });

    // 3. GPW Raw
    const wsGpwRaw = workbook.addWorksheet('GPW Raw');
    const gpwRawHeader = wsGpwRaw.addRow(['Data', 'Nazwa', 'ISIN', 'Waluta', 'Otw.', 'Max', 'Min', 'Zamk.', 'Wolumen', 'Trans.', 'Obrót']);
    gpwRawHeader.eachCell(cell => Object.assign(cell, headerStyle));

    data.forEach(day => {
      day.rawGpwData?.forEach(item => {
        const row = wsGpwRaw.addRow([
          day.date,
          item.name,
          item.isin,
          item.currency,
          parseFloat(item.open.replace(',', '.').replace(/\s/g, '') || '0'),
          parseFloat(item.high.replace(',', '.').replace(/\s/g, '') || '0'),
          parseFloat(item.low.replace(',', '.').replace(/\s/g, '') || '0'),
          parseFloat(item.close.replace(',', '.').replace(/\s/g, '') || '0'),
          item.volume,
          item.transactions,
          parseFloat(item.turnover?.toString().replace(',', '.').replace(/\s/g, '') || '0')
        ]);
        row.eachCell((cell, colIdx) => {
          cell.border = thinBorder;
          if (colIdx >= 5) cell.numFmt = '#,##0.00';
          if (colIdx >= 9 && colIdx <= 10) cell.numFmt = '#,##0';
        });
      });
    });
    wsGpwRaw.columns.forEach(col => col.width = 15);

    // 4. BondSpot Raw
    const wsBsRaw = workbook.addWorksheet('BondSpot Raw');
    const bsRawHeader = wsBsRaw.addRow(['Data', 'Nazwa', 'ISIN', 'Cena K', 'Cena S', 'Pierwsza', 'Maks.', 'Min.', 'Ostatnia', 'Średnia', 'Wolumen', 'Wartość', 'Liczba trans.']);
    bsRawHeader.eachCell(cell => Object.assign(cell, headerStyle));

    data.forEach(day => {
      day.rawBondSpotData?.forEach(item => {
        if (item.allCols) {
          const cols = item.allCols.filter((_: any, i: number) => {
            if (item.allCols.length === 13) return i !== 2;
            return true;
          }).map((val: string, i: number) => {
            if (i >= 2) return parseFloat(val.replace(',', '.').replace(/\s/g, '') || '0');
            return val;
          });
          const row = wsBsRaw.addRow([day.date, ...cols]);
          row.eachCell((cell, colIdx) => {
            cell.border = thinBorder;
            if (colIdx >= 4) cell.numFmt = '#,##0.00';
            if (colIdx >= 11) cell.numFmt = '#,##0';
          });
        }
      });
    });
    wsBsRaw.columns.forEach(col => col.width = 15);

    // Save
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = window.URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = `Obrót_${startDate}-${endDate}.xlsx`;
    anchor.click();
    window.URL.revokeObjectURL(url);
  };


  return (
    <div className="min-h-screen pb-20">
      {/* Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30">
        <div className="max-w-7xl mx-auto px-4 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="bg-indigo-600 p-2 rounded-lg">
              <TrendingUp className="w-5 h-5 text-white" />
            </div>
            <h1 className="font-bold text-xl tracking-tight text-slate-800">Analiza obrotów GPW & Bondspot</h1>
          </div>
          
          <nav className="flex items-center bg-slate-100 p-1 rounded-lg">
            <button 
              onClick={() => setActiveTab('dashboard')}
              className={`flex items-center gap-2 px-4 py-1.5 rounded-md text-sm font-medium transition-all ${activeTab === 'dashboard' ? 'bg-white shadow-sm text-indigo-600' : 'text-slate-500 hover:text-slate-700'}`}
            >
              <LayoutDashboard className="w-4 h-4" />
              Dashboard
            </button>
            <button 
              onClick={() => setActiveTab('obligacje')}
              className={`flex items-center gap-2 px-4 py-1.5 rounded-md text-sm font-medium transition-all ${activeTab === 'obligacje' ? 'bg-white shadow-sm text-indigo-600' : 'text-slate-500 hover:text-slate-700'}`}
            >
              <Layers className="w-4 h-4" />
              Obligacje
            </button>
            <button 
              onClick={() => setActiveTab('logs')}
              className={`flex items-center gap-2 px-4 py-1.5 rounded-md text-sm font-medium transition-all ${activeTab === 'logs' ? 'bg-white shadow-sm text-indigo-600' : 'text-slate-500 hover:text-slate-700'}`}
            >
              <History className="w-4 h-4" />
              Logi
              {logs.some(l => l.type === 'error') && <span className="w-2 h-2 bg-red-500 rounded-full animate-pulse" />}
            </button>
            <button 
              onClick={() => setActiveTab('gpw-raw')}
              className={`flex items-center gap-2 px-4 py-1.5 rounded-md text-sm font-medium transition-all ${activeTab === 'gpw-raw' ? 'bg-white shadow-sm text-indigo-600' : 'text-slate-500 hover:text-slate-700'}`}
            >
              <Download className="w-4 h-4" />
              GPW Raw
            </button>
            <button 
              onClick={() => setActiveTab('bondspot-raw')}
              className={`flex items-center gap-2 px-4 py-1.5 rounded-md text-sm font-medium transition-all ${activeTab === 'bondspot-raw' ? 'bg-white shadow-sm text-indigo-600' : 'text-slate-500 hover:text-slate-700'}`}
            >
              <Download className="w-4 h-4" />
              BondSpot Raw
            </button>
            <div className="w-px h-6 bg-slate-200 mx-2" />
            <button 
              onClick={exportToExcel}
              disabled={data.length === 0}
              className="flex items-center gap-2 px-4 py-1.5 rounded-md text-sm font-bold transition-all text-emerald-600 hover:bg-emerald-50 disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <FileSpreadsheet className="w-4 h-4" />
              Eksportuj obroty
            </button>
          </nav>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 py-8">
        {/* Controls */}
        <section className="bg-white p-6 rounded-2xl shadow-sm border border-slate-200 mb-8 overflow-hidden relative">
          <div className="flex flex-col md:flex-row md:items-end gap-6 relative z-10">
            <div className="space-y-2 flex-1">
              <label className="text-sm font-medium text-slate-500 flex items-center gap-2">
                <Calendar className="w-4 h-4" /> Data początkowa
              </label>
              <input 
                type="date" 
                value={startDate}
                onChange={(e) => setStartDate(e.target.value)}
                className="w-full h-11 px-4 rounded-xl border border-slate-200 bg-slate-50 focus:ring-2 focus:ring-indigo-500/20 focus:border-indigo-500 outline-none transition-all"
              />
            </div>
            <div className="space-y-2 flex-1">
              <label className="text-sm font-medium text-slate-500 flex items-center gap-2">
                <Calendar className="w-4 h-4" /> Data końcowa
              </label>
              <input 
                type="date" 
                value={endDate}
                onChange={(e) => setEndDate(e.target.value)}
                className="w-full h-11 px-4 rounded-xl border border-slate-200 bg-slate-50 focus:ring-2 focus:ring-indigo-500/20 focus:border-indigo-500 outline-none transition-all"
              />
            </div>
            <button 
              onClick={fetchData}
              disabled={loading}
              className="h-11 px-8 bg-indigo-600 hover:bg-indigo-700 disabled:bg-slate-300 text-white font-semibold rounded-xl transition-all flex items-center justify-center gap-2 shadow-lg shadow-indigo-100"
            >
              {loading ? <RefreshCw className="w-4 h-4 animate-spin" /> : <Download className="w-4 h-4" />}
              {loading ? 'Pobieranie...' : 'Pobierz dane'}
            </button>
          </div>
          <div className="absolute top-0 right-0 p-8 opacity-5">
            <BarChart3 className="w-32 h-32 text-indigo-600" />
          </div>
        </section>

        <AnimatePresence mode="wait">
          {activeTab === 'dashboard' ? (
            <motion.div 
              key="dashboard"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              className="space-y-8"
            >
              {/* Summary */}
              {data.length > 0 && (
                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  <div className={`p-8 rounded-3xl border-2 transition-all shadow-sm ${gpwWinner ? 'bg-indigo-50 border-indigo-200 shadow-indigo-100' : 'bg-white border-slate-100'}`}>
                    <div className="flex justify-between items-start mb-4">
                      <span className="text-sm font-bold uppercase tracking-wider text-indigo-600/60">GPW Total</span>
                      {gpwWinner && <span className="bg-indigo-600 text-white text-[10px] font-black px-2 py-0.5 rounded-full uppercase tracking-tighter">Leader</span>}
                    </div>
                    <div className="text-4xl font-black text-slate-900 tracking-tight">
                      {totals.gpw.toLocaleString('pl-PL')}
                    </div>
                    <div className="mt-4 flex items-center gap-2 text-slate-500 text-sm">
                      <div className="h-1.5 flex-1 bg-slate-200 rounded-full overflow-hidden">
                        <motion.div 
                          initial={{ width: 0 }}
                          animate={{ width: `${(totals.gpw / (totals.gpw + totals.bs)) * 100}%` }}
                          className="h-full bg-indigo-600"
                        />
                      </div>
                      <span>{Math.round((totals.gpw / (totals.gpw + totals.bs)) * 100)}%</span>
                    </div>
                  </div>

                  <div className={`p-8 rounded-3xl border-2 transition-all shadow-sm ${!gpwWinner ? 'bg-amber-50 border-amber-200 shadow-amber-100' : 'bg-white border-slate-100'}`}>
                    <div className="flex justify-between items-start mb-4">
                      <span className="text-sm font-bold uppercase tracking-wider text-amber-600/60">BondSpot Total</span>
                      {!gpwWinner && totals.bs > 0 && <span className="bg-amber-600 text-white text-[10px] font-black px-2 py-0.5 rounded-full uppercase tracking-tighter">Leader</span>}
                    </div>
                    <div className="text-4xl font-black text-slate-900 tracking-tight">
                      {totals.bs.toLocaleString('pl-PL')}
                    </div>
                    <div className="mt-4 flex items-center gap-2 text-slate-500 text-sm">
                      <div className="h-1.5 flex-1 bg-slate-200 rounded-full overflow-hidden">
                        <motion.div 
                          initial={{ width: 0 }}
                          animate={{ width: `${(totals.bs / (totals.gpw + totals.bs)) * 100}%` }}
                          className="h-full bg-amber-600"
                        />
                      </div>
                      <span>{Math.round((totals.bs / (totals.gpw + totals.bs)) * 100)}%</span>
                    </div>
                  </div>
                </div>
              )}

              {/* Data Table */}
              <div className="bg-white rounded-3xl shadow-sm border border-slate-200 overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full border-collapse text-left">
                    <thead className="bg-slate-50 border-b border-slate-200">
                      <tr>
                        <th className="px-6 py-4 text-xs font-bold uppercase text-slate-500 tracking-widest">Data / Instrument</th>
                        <th className="px-6 py-4 text-xs font-bold uppercase text-slate-500 tracking-widest">ISIN</th>
                        <th className="px-6 py-4 text-xs font-bold uppercase text-slate-500 tracking-widest bg-indigo-50/50">GPW Wol.</th>
                        <th className="px-6 py-4 text-xs font-bold uppercase text-slate-500 tracking-widest bg-indigo-50/50">GPW Trans.</th>
                        <th className="px-6 py-4 text-xs font-bold uppercase text-slate-500 tracking-widest bg-amber-50/50">BondSpot Wol.</th>
                        <th className="px-6 py-4 text-xs font-bold uppercase text-slate-500 tracking-widest bg-amber-50/50">BondSpot Trans.</th>
                        <th className="px-6 py-4 text-xs font-bold uppercase text-slate-500 tracking-widest">Lider</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {data.length === 0 ? (
                        <tr>
                          <td colSpan={7} className="px-6 py-20 text-center text-slate-400 font-medium italic">
                            Wybierz zakres dat i kliknij "Pobierz dane", aby zobaczyć zestawienie.
                          </td>
                        </tr>
                      ) : (
                        data.map((day) => (
                          <React.Fragment key={day.date}>
                            <tr className="bg-slate-50/50">
                              <td colSpan={7} className="px-6 py-2 font-bold text-xs text-indigo-600 bg-indigo-50/50 border-y border-indigo-100">
                                {day.date}
                              </td>
                            </tr>
                            {Object.entries(day.instruments).sort((a, b) => a[0].localeCompare(b[0])).map(([name, instRaw]) => {
                              const inst = instRaw as DayComparison['instruments'][string];
                              return (
                                <tr key={name} className="hover:bg-slate-50/50 transition-colors">
                                  <td className="px-6 py-4 font-bold text-slate-800 text-sm whitespace-nowrap">{name}</td>
                                  <td className="px-6 py-4 font-mono text-[10px] text-slate-400">{inst.isin}</td>
                                  <td className="px-6 py-4 text-sm font-medium bg-indigo-50/10">
                                    {inst.gpw?.volume.toLocaleString('pl-PL') || '-'}
                                  </td>
                                  <td className="px-6 py-4 text-sm text-slate-500 bg-indigo-50/10">
                                    {inst.gpw?.transactions || '-'}
                                  </td>
                                  <td className="px-6 py-4 text-sm font-medium bg-amber-50/10">
                                    {inst.bondspot?.volume.toLocaleString('pl-PL') || '-'}
                                  </td>
                                  <td className="px-6 py-4 text-sm text-slate-500 bg-amber-50/10">
                                    {inst.bondspot?.transactions || '-'}
                                  </td>
                                  <td className="px-6 py-4">
                                    {inst.winner !== 'Draw' ? (
                                      <span className={`px-2 py-1 rounded-lg text-[10px] font-black uppercase tracking-tight ${inst.winner === 'GPW' ? 'bg-indigo-100 text-indigo-700' : 'bg-amber-100 text-amber-700'}`}>
                                        {inst.winner}
                                      </span>
                                    ) : (
                                      <span className="text-slate-300 text-xs">-</span>
                                    )}
                                  </td>
                                </tr>
                              );
                            })}
                          </React.Fragment>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </motion.div>
          ) : activeTab === 'logs' ? (
            <motion.div 
              key="logs"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              className="bg-[#0f172a] rounded-3xl shadow-xl p-8 overflow-hidden border border-slate-800"
            >
              <div className="flex items-center justify-between mb-6">
                <h3 className="text-white font-bold flex items-center gap-2">
                  <History className="w-4 h-4 text-slate-400" /> System Logs
                </h3>
                <button 
                  onClick={() => setLogs([])}
                  className="text-xs text-slate-500 hover:text-white transition-colors"
                >
                  Wyczyść logi
                </button>
              </div>
              <div className="space-y-3 font-mono text-[11px] max-h-[600px] overflow-y-auto pr-4 custom-scrollbar">
                {logs.length === 0 ? (
                  <div className="text-slate-600 italic py-10 text-center">Brak logów do wyświetlenia. Uruchom pobieranie danych.</div>
                ) : (
                  logs.map((log, i) => (
                    <div key={i} className={`flex gap-4 p-3 rounded-lg border leading-relaxed ${
                      log.type === 'error' ? 'bg-red-500/5 border-red-500/20 text-red-400' : 
                      log.type === 'success' ? 'bg-emerald-500/5 border-emerald-500/20 text-emerald-400' : 
                      'bg-slate-800/20 border-slate-800/50 text-slate-400'
                    }`}>
                      <span className="text-slate-600 shrink-0 select-none">
                        [{format(new Date(log.timestamp), 'HH:mm:ss')}]
                      </span>
                      <div className="flex items-start gap-2">
                        {log.type === 'error' && <AlertCircle className="w-3.5 h-3.5 mt-0.5" />}
                        {log.type === 'success' && <CheckCircle2 className="w-3.5 h-3.5 mt-0.5" />}
                        {log.message}
                      </div>
                    </div>
                  ))
                )}
              </div>
            </motion.div>
          ) : activeTab === 'gpw-raw' ? (
             <motion.div 
               key="gpw-raw"
               initial={{ opacity: 0, y: 10 }}
               animate={{ opacity: 1, y: 0 }}
               exit={{ opacity: 0, y: -10 }}
               className="bg-white rounded-3xl shadow-sm border border-slate-200 overflow-hidden"
             >
               <div className="p-6 border-b border-slate-100 flex items-center justify-between">
                 <h3 className="font-bold text-slate-800 flex items-center gap-2">
                   <Download className="w-4 h-4 text-indigo-600" /> Podgląd importu GPW
                 </h3>
                 <span className="text-xs text-slate-400">Surowe dane zeskane z gpw.pl</span>
               </div>
               <div className="overflow-x-auto">
                 <table className="w-full text-left border-collapse">
                   <thead className="bg-slate-50 border-b border-slate-200 text-[10px] font-bold uppercase tracking-widest text-slate-500">
                     <tr>
                       <th className="px-6 py-4">Data</th>
                       <th className="px-6 py-4">Nazwa instrumentu</th>
                       <th className="px-6 py-4">Kod ISIN</th>
                       <th className="px-6 py-4 whitespace-nowrap">Waluta</th>
                       <th className="px-6 py-4">Kursy (Otw/Max/Min/Zamk)</th>
                       <th className="px-6 py-4 text-right">Wolumen</th>
                       <th className="px-6 py-4 text-right">Liczba transakcji</th>
                       <th className="px-6 py-4 text-right">Obroty</th>
                     </tr>
                   </thead>
                   <tbody className="divide-y divide-slate-100 text-slate-500">
                     {data.length === 0 ? (
                       <tr><td colSpan={8} className="px-6 py-20 text-center">Brak danych. Uruchom pobieranie.</td></tr>
                     ) : (
                       data.map(day => (
                         day.rawGpwData && day.rawGpwData.map((item, idx) => (
                           <tr key={`${day.date}-${idx}`} className="text-sm hover:bg-slate-50">
                             <td className="px-6 py-3 whitespace-nowrap">{day.date}</td>
                             <td className="px-6 py-3 font-semibold text-slate-700">{item.name}</td>
                             <td className="px-6 py-3 font-mono text-[10px]">{item.isin}</td>
                             <td className="px-6 py-3">{item.currency}</td>
                             <td className="px-6 py-3 text-[10px] text-slate-400">
                               {item.open} / {item.high} / {item.low} / {item.close}
                             </td>
                             <td className="px-6 py-3 text-right font-medium text-slate-800">{item.volume.toLocaleString('pl-PL')}</td>
                             <td className="px-6 py-3 text-right">{item.transactions}</td>
                             <td className="px-6 py-3 text-right text-indigo-600">{item.turnover}</td>
                           </tr>
                         ))
                       ))
                     )}
                   </tbody>
                 </table>
               </div>
             </motion.div>
           ) : activeTab === 'bondspot-raw' ? (
             <motion.div 
               key="bondspot-raw"
               initial={{ opacity: 0, y: 10 }}
               animate={{ opacity: 1, y: 0 }}
               exit={{ opacity: 0, y: -10 }}
               className="bg-white rounded-3xl shadow-sm border border-slate-200 overflow-hidden"
             >
               <div className="p-6 border-b border-slate-100 flex items-center justify-between">
                 <h3 className="font-bold text-slate-800 flex items-center gap-2">
                   <Download className="w-4 h-4 text-indigo-600" /> Podgląd importu BondSpot
                 </h3>
                 <span className="text-xs text-slate-400">Surowe dane zeskane z bondspot.pl</span>
               </div>
               <div className="overflow-x-auto">
                 <table className="w-full text-left border-collapse">
                   <thead className="bg-slate-50 border-b border-slate-200 text-[10px] font-bold uppercase tracking-widest text-slate-500">
                     <tr>
                       <th className="px-6 py-4">Data</th>
                       <th className="px-6 py-4">Nazwa instrumentu</th>
                       <th className="px-6 py-4">ISIN</th>
                       <th className="px-6 py-4 text-right">Cena K</th>
                       <th className="px-6 py-4 text-right">Cena S</th>
                       <th className="px-6 py-4 text-right">Pierwsza</th>
                       <th className="px-6 py-4 text-right">Maks.</th>
                       <th className="px-6 py-4 text-right">Min.</th>
                       <th className="px-6 py-4 text-right">Ostatnia</th>
                       <th className="px-6 py-4 text-right">Średnia</th>
                       <th className="px-6 py-4 text-right">Wolumen</th>
                       <th className="px-6 py-4 text-right">Wartość</th>
                       <th className="px-6 py-4 text-right">Liczba trans.</th>
                     </tr>
                   </thead>
                   <tbody className="divide-y divide-slate-100 text-slate-500">
                     {data.length === 0 ? (
                       <tr><td colSpan={13} className="px-6 py-20 text-center">Brak danych. Uruchom pobieranie.</td></tr>
                     ) : (
                       data.map(day => (
                         day.rawBondSpotData && day.rawBondSpotData.map((item, idx) => (
                           <tr key={`${day.date}-${idx}`} className="text-sm hover:bg-slate-50">
                             <td className="px-6 py-3 whitespace-nowrap font-mono text-xs text-slate-400">{day.date}</td>
                             {item.allCols ? (
                               item.allCols.filter((_: any, i: number) => {
                                 // Skip index 2 (Waluta) if the BondSpot table has 13 columns
                                 if (item.allCols.length === 13) return i !== 2;
                                 return true;
                               }).map((val: string, colIdx: number) => (
                                 <td key={colIdx} className={`px-4 py-3 ${colIdx > 1 ? 'text-right' : ''} ${colIdx === 0 ? 'font-semibold text-slate-700' : ''}`}>
                                   {val}
                                 </td>
                               ))
                             ) : (
                               <>
                                 <td className="px-6 py-3 font-semibold text-slate-700">{item.name}</td>
                                 <td className="px-6 py-3 font-mono text-[10px]">{item.isin}</td>
                                 <td colSpan={10} className="px-6 py-3 text-center italic text-slate-300">N/A (Legacy)</td>
                               </>
                             )}
                           </tr>
                         ))
                       ))
                     )}
                   </tbody>
                 </table>
               </div>
             </motion.div>
           ) : (
             <motion.div 
               key="obligacje"
               initial={{ opacity: 0, y: 10 }}
               animate={{ opacity: 1, y: 0 }}
               exit={{ opacity: 0, y: -10 }}
               className="space-y-6"
             >
               <div className="bg-white p-6 rounded-3xl border border-slate-200 shadow-sm">
                 <h3 className="text-sm font-bold uppercase tracking-wider text-slate-400 mb-4 px-2">Wybierz rodzinę obligacji</h3>
                 <div className="flex flex-wrap gap-2">
                   {bondFamilies.length === 0 ? (
                     <div className="w-full text-center py-6 text-slate-400 italic">Brak danych. Pobierz dane, aby zobaczyć rodziny obligacji.</div>
                   ) : (
                     bondFamilies.map(family => (
                       <button
                         key={family}
                         onClick={() => setSelectedFamily(family)}
                         className={`px-6 py-2.5 rounded-xl text-sm font-bold transition-all border ${
                           selectedFamily === family 
                           ? 'bg-indigo-600 border-indigo-600 text-white shadow-lg shadow-indigo-100' 
                           : 'bg-slate-50 border-slate-100 text-slate-600 hover:bg-white hover:border-slate-300'
                         }`}
                       >
                         {family}
                       </button>
                     ))
                   )}
                 </div>
               </div>

               {selectedFamily && bondDetails && (
                  <div className="space-y-12 pb-4">
                    <div className="flex flex-col px-2 mb-6">
                      <span className="text-[10px] font-black text-indigo-600 uppercase tracking-widest mb-1">Zestawienie dla rodziny</span>
                      <h3 className="font-black text-slate-900 text-3xl tracking-tighter">{selectedFamily}</h3>
                    </div>

                    <div className="flex flex-wrap gap-8 items-start justify-center md:justify-start">
                      {bondDetails.map((bond) => (
                        <div key={bond.bondName} className="flex flex-wrap gap-6 items-start">
                          {bond.months.map((month: any) => (
                            <div key={`${bond.bondName}-${month.name}`} className="min-w-[280px] max-w-[320px] shadow-sm hover:shadow-md transition-shadow">
                              {/* Header: Bond Name */}
                              <div className="bg-yellow-400 border-2 border-black p-2 text-center font-bold text-sm select-none">
                                {bond.bondName}
                              </div>
                              
                              <table className="w-full border-collapse border-x-2 border-b-2 border-black text-center text-xs bg-white">
                                <thead>
                                  <tr className="border-b-2 border-black">
                                    <th className="border-r-2 border-black p-2 lowercase w-1/3 h-10">{month.name}</th>
                                    <th className="p-2 italic font-black h-10 text-sm">Wolumen</th>
                                  </tr>
                                  <tr className="border-b-2 border-black h-10 bg-slate-50">
                                    <th className="border-r-2 border-black p-1 italic font-normal text-[10px]">Data sesji</th>
                                    <th className="border-r-2 border-black p-1 text-[10px] uppercase font-bold tracking-tighter">GPW</th>
                                    <th className="p-1 text-[10px] uppercase font-bold tracking-tighter">Bondspot</th>
                                  </tr>
                                </thead>
                                <tbody>
                                  {month.sessions.map((s: any) => (
                                    <tr key={s.date} className="h-8 hover:bg-slate-50 transition-colors">
                                      <td className="border-r-2 border-black font-medium text-slate-500">{s.day}</td>
                                      <td className="border-r-2 border-black">{s.gpwVol > 0 ? s.gpwVol.toLocaleString('pl-PL') : '0'}</td>
                                      <td className="">{s.bsVol > 0 ? s.bsVol.toLocaleString('pl-PL') : '0'}</td>
                                    </tr>
                                  ))}
                                  <tr className="border-t-2 border-black bg-slate-900 text-white font-bold h-10">
                                    <td className="border-r-2 border-white text-[9px] uppercase tracking-tighter">Suma {bond.bondName}</td>
                                    <td className="border-r-2 border-white">{bond.summary.totalGpwVol.toLocaleString('pl-PL')}</td>
                                    <td>{bond.summary.totalBsVol.toLocaleString('pl-PL')}</td>
                                  </tr>
                                </tbody>
                              </table>
                            </div>
                          ))}
                        </div>
                      ))}
                    </div>
                  </div>
                )}
             </motion.div>
           )}
         </AnimatePresence>
      </main>
      <Analytics />
    </div>
  );
}
