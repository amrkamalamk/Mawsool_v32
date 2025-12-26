
import React, { useState } from 'react';
import * as XLSX from 'https://esm.sh/xlsx';

interface ForecastInterval {
  hour: number;
  dayOfWeek: number;
  requiredAgents: number;
  avgCalls: number;
  avgAht: number;
}

const PlannerTab: React.FC<{ queueId: string }> = () => {
  const [forecast, setForecast] = useState<ForecastInterval[] | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [error, setError] = useState<string | null>(null);

  /**
   * Erlang C Implementation for 90/10 SL
   */
  const calculateRequiredAgents = (callsPerHour: number, aht: number): number => {
    if (callsPerHour <= 0 || aht <= 0) return 0;

    const lambda = callsPerHour / 3600;
    const u = lambda * aht; // Traffic Intensity (Erlangs)
    
    let m = Math.ceil(u) + 1;
    let sl = 0;

    const logFactorial = (n: number): number => {
      let res = 0;
      for (let i = 2; i <= n; i++) res += Math.log(i);
      return res;
    };

    while (sl < 0.90 && m < 500) {
      const logSum = Array.from({ length: m }, (_, k) => (k * Math.log(u)) - logFactorial(k));
      const sumTerms = logSum.map(s => Math.exp(s)).reduce((a, b) => a + b, 0);
      
      const lastTerm = Math.exp((m * Math.log(u)) - logFactorial(m)) * (m / (m - u));
      const probWait = lastTerm / (sumTerms + lastTerm);
      
      sl = 1 - (probWait * Math.exp(-(m - u) * (10 / aht)));
      
      if (sl >= 0.90) break;
      m++;
    }

    return m;
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsProcessing(true);
    setError(null);

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const data = new Uint8Array(event.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });

        const callsSheet = workbook.Sheets['Calls'] || workbook.Sheets[workbook.SheetNames[0]];
        const ahtSheet = workbook.Sheets['AHT'] || workbook.Sheets[workbook.SheetNames[1]];

        if (!callsSheet || !ahtSheet) {
          throw new Error('Could not find "Calls" and "AHT" tabs in the file.');
        }

        const callsData: any[][] = XLSX.utils.sheet_to_json(callsSheet, { header: 1 });
        const ahtData: any[][] = XLSX.utils.sheet_to_json(ahtSheet, { header: 1 });

        const intervals: ForecastInterval[] = [];
        const hours = [9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 0, 1, 2];

        for (let dow = 0; dow < 7; dow++) {
          hours.forEach((h, hIdx) => {
            const row = callsData.find(r => r[0] == h) || callsData[hIdx + 1];
            const ahtRow = ahtData.find(r => r[0] == h) || ahtData[hIdx + 1];

            if (row && ahtRow) {
              const callsWeek1 = Number(row[dow + 1]) || 0;
              const callsWeek2 = Number(row[dow + 8]) || 0;
              const ahtWeek1 = Number(ahtRow[dow + 1]) || 0;
              const ahtWeek2 = Number(ahtRow[dow + 8]) || 0;

              const avgCalls = (callsWeek1 + callsWeek2) / 2;
              const avgAht = (ahtWeek1 + ahtWeek2) / 2;

              const required = calculateRequiredAgents(avgCalls, avgAht);

              intervals.push({
                hour: h,
                dayOfWeek: dow,
                requiredAgents: required,
                avgCalls: Math.round(avgCalls),
                avgAht: Math.round(avgAht)
              });
            }
          });
        }

        setForecast(intervals);
      } catch (err: any) {
        setError(err.message);
      } finally {
        setIsProcessing(false);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const getIntensityClass = (required: number) => {
    if (required <= 0) return 'text-slate-400 bg-slate-50 dark:bg-slate-800/20';
    if (required > 15) return 'text-white bg-red-500/80 dark:bg-red-900/40';
    if (required > 5) return 'text-slate-900 bg-amber-400/80 dark:bg-amber-600/40';
    return 'text-emerald-700 bg-emerald-100/80 dark:bg-emerald-900/30';
  };

  const days = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  const hours = [9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 0, 1, 2];

  return (
    <div className="space-y-10 animate-in fade-in duration-500">
      <div className="bg-indigo-900/5 dark:bg-indigo-900/20 p-8 rounded-[3rem] border border-indigo-100 dark:border-indigo-900/30 flex flex-col md:flex-row items-center justify-between gap-8">
        <div className="flex items-center gap-5">
           <div className="w-14 h-14 bg-indigo-600 rounded-[1.5rem] flex items-center justify-center text-white shadow-xl">
              <i className="fa-solid fa-file-import text-2xl"></i>
           </div>
           <div>
              <p className="text-[10px] font-black uppercase text-indigo-600 dark:text-indigo-400 tracking-widest leading-none">Local Intelligence Engine</p>
              <h3 className="text-2xl font-black text-slate-900 dark:text-white uppercase mt-1 tracking-tight">Staffing Planner</h3>
           </div>
        </div>
        
        <div className="w-full md:w-auto">
          <label className="group cursor-pointer block">
            <div className="px-8 py-4 bg-white dark:bg-slate-800 rounded-3xl border-2 border-dashed border-slate-200 dark:border-slate-700 hover:border-indigo-500 dark:hover:border-indigo-400 transition-all flex items-center gap-4 shadow-sm">
              <i className="fa-solid fa-cloud-arrow-up text-indigo-500 group-hover:animate-bounce"></i>
              <div className="text-left">
                <p className="text-[10px] font-black uppercase text-slate-900 dark:text-white">Upload mawsool-sc.csv</p>
                <p className="text-[8px] text-slate-500 uppercase tracking-widest mt-0.5">14 Days Data • Calls & AHT Tabs</p>
              </div>
              <input type="file" className="hidden" accept=".csv, .xlsx" onChange={handleFileUpload} />
            </div>
          </label>
        </div>
      </div>

      {error && (
        <div className="p-6 bg-red-50 dark:bg-red-900/10 border border-red-100 dark:border-red-900/20 rounded-3xl text-center">
          <p className="text-sm font-bold text-red-600 dark:text-red-400 uppercase tracking-tighter">
            <i className="fa-solid fa-circle-exclamation mr-2"></i> {error}
          </p>
        </div>
      )}

      {isProcessing ? (
        <div className="py-20 flex flex-col items-center gap-4">
          <div className="w-10 h-10 border-4 border-indigo-600 border-t-transparent rounded-full animate-spin"></div>
          <p className="text-[10px] font-black uppercase tracking-widest text-slate-500">Executing Erlang C Model (SL 90/10)...</p>
        </div>
      ) : forecast ? (
        <div className="overflow-x-auto custom-scrollbar rounded-[3rem] border border-slate-100 dark:border-slate-800 shadow-xl bg-white dark:bg-slate-900">
          <table className="w-full border-collapse text-left min-w-[900px]">
            <thead>
              <tr className="bg-slate-50 dark:bg-slate-800/60">
                <th className="p-6 border-b border-r border-slate-100 dark:border-slate-800 text-[10px] font-black uppercase text-slate-400 tracking-[0.2em] sticky left-0 z-20 bg-inherit">Interval</th>
                {days.map((day, i) => (
                  <th key={i} className="p-6 border-b border-slate-100 dark:border-slate-800 text-center text-[10px] font-black uppercase text-indigo-600 dark:text-indigo-400 tracking-widest">{day}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {hours.map((h, hIdx) => {
                const displayHour = `${h.toString().padStart(2, '0')}:00 - ${(h === 23 ? 0 : h + 1).toString().padStart(2, '0')}:00`;
                return (
                  <tr key={hIdx} className="hover:bg-slate-50/50 dark:hover:bg-slate-800/20 transition-colors">
                    <td className="p-4 border-b border-r border-slate-100 dark:border-slate-800 font-black text-[10px] text-slate-500 uppercase tracking-widest sticky left-0 z-10 bg-white dark:bg-slate-900">
                      {displayHour}
                    </td>
                    {days.map((_, dow) => {
                      const interval = forecast.find(i => i.dayOfWeek === dow && i.hour === h);
                      const required = interval?.requiredAgents || 0;
                      return (
                        <td key={dow} className={`p-4 border-b border-r border-slate-100 dark:border-slate-800 text-center font-black text-lg transition-all ${getIntensityClass(required)}`}>
                          {required}
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      ) : (
        <div className="py-20 text-center space-y-4 bg-slate-50 dark:bg-slate-900/40 rounded-[3rem] border border-slate-100 dark:border-slate-800/40">
           <i className="fa-solid fa-table-list text-5xl text-slate-200 dark:text-slate-800"></i>
           <p className="text-sm font-bold text-slate-400 uppercase tracking-widest">Upload local history to generate roster</p>
        </div>
      )}

      <div className="bg-slate-50 dark:bg-slate-800/40 p-10 rounded-[3rem] border border-slate-100 dark:border-slate-800 space-y-6">
        <h4 className="text-[10px] font-black uppercase text-slate-500 tracking-[0.2em] flex items-center gap-2">
          <i className="fa-solid fa-circle-info text-indigo-500"></i> Service Level Assumptions
        </h4>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-8">
          <div className="space-y-1">
            <p className="text-[8px] font-black text-slate-400 uppercase">Calculation Method</p>
            <p className="text-xs font-bold text-slate-700 dark:text-slate-300">Erlang C Probability Model</p>
          </div>
          <div className="space-y-1">
            <p className="text-[8px] font-black text-slate-400 uppercase">Target SLA</p>
            <p className="text-xs font-bold text-slate-700 dark:text-slate-300">90% of calls within 10 seconds</p>
          </div>
          <div className="space-y-1">
            <p className="text-[8px] font-black text-slate-400 uppercase">Input Scope</p>
            <p className="text-xs font-bold text-slate-700 dark:text-slate-300">14-Day Average Profile</p>
          </div>
          <div className="space-y-1">
            <p className="text-[8px] font-black text-slate-400 uppercase">Baghdad Window</p>
            <p className="text-xs font-bold text-slate-700 dark:text-slate-300">09:00 AM to 03:00 AM (+1d)</p>
          </div>
        </div>
      </div>
    </div>
  );
};

export default PlannerTab;
