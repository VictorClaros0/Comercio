'use client';

import { useEffect, useState } from 'react';
import { Line, Bar, Pie, Doughnut, Scatter } from 'react-chartjs-2';
import {
  Chart as ChartJS,
  CategoryScale,
  LinearScale,
  PointElement,
  LineElement,
  BarElement,
  ArcElement,
  Title,
  Tooltip,
  Legend,
} from 'chart.js';
import * as XLSX from 'xlsx';
import Image from 'next/image';

// Register ChartJS components
ChartJS.register(
  CategoryScale,
  LinearScale,
  PointElement,
  LineElement,
  BarElement,
  ArcElement,
  Title,
  Tooltip,
  Legend,
);

function groupBy(
  data: any[],
  groupKey: string,
  valueKey: string,
  filter: Record<string, string> = {}
): Record<string, number> {
  const result: Record<string, number> = {};
  data.forEach((item: any) => {
    let match = true;
    Object.entries(filter).forEach(([k, v]) => {
      if (v && item[k] !== v) match = false;
    });
    if (!match) return;
    const key = item[groupKey];
    let value = item[valueKey];
    if (typeof value === 'string') {
      value = parseFloat(value.replace(/,/g, '').replace(/\./g, ''));
    }
    if (!isNaN(value)) {
      result[key] = (result[key] || 0) + value;
    }
  });
  return result;
}

// Paleta de colores para departamentos
const departmentColors = [
  '#2563eb', '#f59e42', '#a21caf', '#059669', '#e11d48', '#fbbf24', '#6366f1', '#10b981', '#f472b6', '#7c3aed', '#f43f5e', '#0ea5e9', '#facc15', '#22d3ee', '#a3e635', '#f87171', '#c026d3', '#fb7185', '#14b8a6', '#fcd34d'
];

// Agrupa por departamento y mes (o año+mes)
function groupByDeptAndMonth(data: any[], valueKey: string) {
  const result: Record<string, Record<string, number>> = {};
  data.forEach((item) => {
    const dept = item.Departamento;
    const mes = item.Mes;
    const year = item.Año;
    const label = year ? `${year}-${mes}` : mes;
    let value = item[valueKey];
    if (typeof value === 'string') {
      value = parseFloat(value.replace(/,/g, '').replace(/\./g, ''));
    }
    if (!isNaN(value)) {
      if (!result[dept]) result[dept] = {};
      result[dept][label] = (result[dept][label] || 0) + value;
    }
  });
  return result;
}

// Devuelve los top N departamentos por suma total
function getTopDepartments(grouped: Record<string, Record<string, number>>, n: number) {
  return Object.entries(grouped)
    .map(([dept, vals]) => [dept, Object.values(vals).reduce((a, b) => a + b, 0)] as [string, number])
    .sort((a, b) => b[1] - a[1])
    .slice(0, n)
    .map(([dept]) => dept);
}

// Función para calcular correlación de Pearson y p-valor
function pearsonCorrelation(x: number[], y: number[]) {
  const n = x.length;
  const meanX = x.reduce((a, b) => a + b, 0) / n;
  const meanY = y.reduce((a, b) => a + b, 0) / n;
  const num = x.map((xi, i) => (xi - meanX) * (y[i] - meanY)).reduce((a, b) => a + b, 0);
  const denX = Math.sqrt(x.map(xi => (xi - meanX) ** 2).reduce((a, b) => a + b, 0));
  const denY = Math.sqrt(y.map(yi => (yi - meanY) ** 2).reduce((a, b) => a + b, 0));
  const r = num / (denX * denY);
  // p-valor aproximado para n > 3
  const t = r * Math.sqrt((n - 2) / (1 - r * r));
  const p = 2 * (1 - tDistributionCDF(Math.abs(t), n - 2));
  return { r, p };
}

// CDF de t-student (aprox)
function tDistributionCDF(t: number, df: number) {
  // Usamos aproximación de la función beta incompleta
  function betacf(x: number, a: number, b: number) {
    let fpmin = 1e-30, m = 1, qab = a + b, qap = a + 1, qam = a - 1, c = 1, d = 1 - qab * x / qap;
    if (Math.abs(d) < fpmin) d = fpmin;
    d = 1 / d; let h = d;
    for (; m <= 100; m++) {
      let m2 = 2 * m, aa = m * (b - m) * x / ((qam + m2) * (a + m2));
      d = 1 + aa * d; if (Math.abs(d) < fpmin) d = fpmin; c = 1 + aa / c; if (Math.abs(c) < fpmin) c = fpmin; d = 1 / d; h *= d * c;
      aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2));
      d = 1 + aa * d; if (Math.abs(d) < fpmin) d = fpmin; c = 1 + aa / c; if (Math.abs(c) < fpmin) c = fpmin; d = 1 / d; h *= d * c;
      if (Math.abs(aa) < 1e-7) break;
    }
    return h;
  }
  function betai(x: number, a: number, b: number) {
    let bt = (x === 0 || x === 1) ? 0 : Math.exp(
      a * Math.log(x) + b * Math.log(1 - x) -
      Math.log(gamma(a)) - Math.log(gamma(b)) + Math.log(gamma(a + b))
    );
    if (x < 0 || x > 1) return 0;
    if (x < (a + 1) / (a + b + 2)) return bt * betacf(x, a, b) / a;
    else return 1 - bt * betacf(1 - x, b, a) / b;
  }
  function gamma(z: number) {
    // Lanczos approximation
    const g = 7, p = [0.99999999999980993, 676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059, 12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7];
    let x = p[0];
    for (let i = 1; i < g + 2; i++) x += p[i] / (z + i - 1);
    let t = z + g - 0.5;
    return Math.sqrt(2 * Math.PI) * Math.pow(t, z - 0.5) * Math.exp(-t) * x;
  }
  let a = df / 2, b = 0.5, x = df / (df + t * t);
  return betai(x, a, b);
}

// Función para calcular la regresión lineal (y = m*x + b)
function linearRegression(x: number[], y: number[]) {
  const n = x.length;
  const meanX = x.reduce((a, b) => a + b, 0) / n;
  const meanY = y.reduce((a, b) => a + b, 0) / n;
  const num = x.map((xi, i) => (xi - meanX) * (y[i] - meanY)).reduce((a, b) => a + b, 0);
  const den = x.map(xi => (xi - meanX) ** 2).reduce((a, b) => a + b, 0);
  const m = num / den;
  const b = meanY - m * meanX;
  return { m, b };
}

export default function Home() {
  const [data, setData] = useState<any>(null);
  const [error, setError] = useState<string | null>(null);
  const [selectedYear, setSelectedYear] = useState<string>('');
  const [selectedDept, setSelectedDept] = useState<string>('');
  const [selectedType, setSelectedType] = useState<string>('');
  const [selectedMonth, setSelectedMonth] = useState<string>('');
  const [selectedCost, setSelectedCost] = useState<string>('');
  const [sidebarOpen, setSidebarOpen] = useState(false);

  useEffect(() => {
    const fetchData = async () => {
      try {
        const response = await fetch('/BASE CORREGIDA 1.xlsx');
        if (!response.ok) {
          throw new Error('Error al cargar el archivo');
        }
        const arrayBuffer = await response.arrayBuffer();
        const workbook = XLSX.read(arrayBuffer);
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(worksheet);
        setData(jsonData);
      } catch (error) {
        setError('Error al cargar los datos. Por favor, verifica que el archivo existe y tiene el formato correcto.');
      }
    };
    fetchData();
  }, []);

  if (error) return <div className="p-8 text-red-500">{error}</div>;
  if (!data) return <div className="p-8">Cargando datos...</div>;

  // Opciones de filtro
  const years = Array.from(new Set(data.map((d:any) => d.Año))).filter(Boolean);
  const depts = Array.from(new Set(data.map((d:any) => d.Departamento))).filter(Boolean);
  const types = Array.from(new Set(data.map((d:any) => d.Tipo))).filter(Boolean);
  const months = Array.from(new Set(data.map((d:any) => d.Mes))).filter(Boolean);

  // Filtro de costo
  function getCostCategory(valor: number) {
    if (valor < 1000000) return 'Bajo';
    if (valor <= 3000000) return 'Medio';
    return 'Alto';
  }

  // Filtro compuesto
  function filterData(item: any) {
    let match = true;
    if (selectedYear && item.Año !== selectedYear) match = false;
    if (selectedDept && item.Departamento !== selectedDept) match = false;
    if (selectedType && item.Tipo !== selectedType) match = false;
    if (selectedMonth && item.Mes !== selectedMonth) match = false;
    if (selectedCost) {
      let valor = item.Valor_FOB_USD;
      if (typeof valor === 'string') valor = parseFloat(valor.replace(/,/g, '').replace(/\./g, ''));
      if (getCostCategory(valor) !== selectedCost) match = false;
    }
    return match;
  }
  const filteredData = data.filter(filterData);

  // 1. Valor FOB USD por Mes
  const groupedFobMes = groupBy(
    filteredData,
    'Mes',
    'Valor_FOB_USD',
  );
  const labelsFobMes = Object.keys(groupedFobMes);
  const valuesFobMes = Object.values(groupedFobMes);

  // 2. Peso Bruto Kg por Mes
  const groupedPesoMes = groupBy(
    filteredData,
    'Mes',
    'Peso_Bruto_Kg',
  );
  const labelsPesoMes = Object.keys(groupedPesoMes);
  const valuesPesoMes = Object.values(groupedPesoMes);

  // 3. Valor FOB USD por Departamento
  const groupedFobDeptMulti = groupByDeptAndMonth(filteredData, 'Valor_FOB_USD');
  const topFobDepts = getTopDepartments(groupedFobDeptMulti, 8);
  const allLabelsFobDept = Array.from(new Set(Object.values(groupedFobDeptMulti).flatMap(obj => Object.keys(obj)))).sort();
  const datasetsFobDept = topFobDepts.map((dept, i) => {
    const values = allLabelsFobDept.map(label => groupedFobDeptMulti[dept]?.[label] || 0);
    return {
      label: dept,
      data: values,
      borderColor: departmentColors[i % departmentColors.length],
      backgroundColor: departmentColors[i % departmentColors.length],
      tension: 0.4,
      fill: false,
    };
  });

  // 4. Valor FOB USD por Tipo
  const groupedFobTipo = groupBy(
    filteredData,
    'Tipo',
    'Valor_FOB_USD',
  );
  const labelsFobTipo = Object.keys(groupedFobTipo);
  const valuesFobTipo = Object.values(groupedFobTipo);

  // 5. Peso Bruto Kg por Departamento
  const groupedPesoDeptMulti = groupByDeptAndMonth(filteredData, 'Peso_Bruto_Kg');
  const topPesoDepts = getTopDepartments(groupedPesoDeptMulti, 8);
  const allLabelsPesoDept = Array.from(new Set(Object.values(groupedPesoDeptMulti).flatMap(obj => Object.keys(obj)))).sort();
  const datasetsPesoDept = topPesoDepts.map((dept, i) => {
    const values = allLabelsPesoDept.map(label => groupedPesoDeptMulti[dept]?.[label] || 0);
    return {
      label: dept,
      data: values,
      borderColor: departmentColors[i % departmentColors.length],
      backgroundColor: departmentColors[i % departmentColors.length],
      tension: 0.4,
      fill: false,
    };
  });

  // SCATTER PLOTS
  // 1. Por Mes
  const scatterDataMes = filteredData.map((item: any) => {
    const peso = parseFloat((item.Peso_Bruto_Kg || '').toString().replace(/,/g, '').replace(/\./g, ''));
    const valor = parseFloat((item.Valor_FOB_USD || '').toString().replace(/,/g, '').replace(/\./g, ''));
    if (!peso || !valor) return null;
    return { x: peso, y: valor / peso };
  }).filter(Boolean);
  const scatterXMes = scatterDataMes.map((d: any) => d.x);
  const scatterYMes = scatterDataMes.map((d: any) => d.y);
  const regMes = linearRegression(scatterXMes, scatterYMes);
  const { r: corrMes, p: pvalMes } = pearsonCorrelation(scatterXMes, scatterYMes);
  const trendlineMes = [
    { x: Math.min(...scatterXMes), y: regMes.m * Math.min(...scatterXMes) + regMes.b },
    { x: Math.max(...scatterXMes), y: regMes.m * Math.max(...scatterXMes) + regMes.b },
  ];

  // 2. Por Departamento
  const scatterDataDept = filteredData.map((item: any) => {
    const peso = parseFloat((item.Peso_Bruto_Kg || '').toString().replace(/,/g, '').replace(/\./g, ''));
    const valor = parseFloat((item.Valor_FOB_USD || '').toString().replace(/,/g, '').replace(/\./g, ''));
    if (!peso || !valor) return null;
    return { x: peso, y: valor / peso };
  }).filter(Boolean);
  const scatterXDept = scatterDataDept.map((d: any) => d.x);
  const scatterYDept = scatterDataDept.map((d: any) => d.y);
  const regDept = linearRegression(scatterXDept, scatterYDept);
  const { r: corrDept, p: pvalDept } = pearsonCorrelation(scatterXDept, scatterYDept);
  const trendlineDept = [
    { x: Math.min(...scatterXDept), y: regDept.m * Math.min(...scatterXDept) + regDept.b },
    { x: Math.max(...scatterXDept), y: regDept.m * Math.max(...scatterXDept) + regDept.b },
  ];

  const baseOptions = {
    responsive: true,
    plugins: {
      legend: { position: 'top' as const },
    },
    scales: { y: { beginAtZero: true } },
  };

  return (
    <div className="flex min-h-screen bg-black">
      {/* Sidebar */}
      <aside className={`z-30 fixed md:static top-0 left-0 h-full w-72 bg-gradient-to-b from-[#232323] via-[#2d2d2d] to-[#3a3a3a] shadow-2xl rounded-r-3xl flex flex-col items-center py-6 text-white transition-transform duration-300 md:translate-x-0 ${sidebarOpen ? 'translate-x-0' : '-translate-x-full'} md:w-64 md:translate-x-0`}>
        {/* Logo y botón hamburguesa */}
        <div className="w-full flex items-center justify-between px-6 mb-4 md:mb-0">
          <div className="w-20 h-20 bg-white rounded-full flex items-center justify-center shadow-lg border-4 border-[#800000] overflow-hidden">
            <Image
              src="/images/Logo_Univalle.png"
              alt="Logo Univalle"
              width={80}
              height={80}
              className="object-contain"
            />
          </div>
          <button className="md:hidden ml-4 text-3xl hover:text-yellow-400 transition-colors" onClick={() => setSidebarOpen(false)}>&times;</button>
        </div>
        <h2 className="text-3xl font-extrabold mb-2 text-center tracking-wide drop-shadow-lg">Barras<br />Económicas</h2>
        <div className="w-2/3 h-1 bg-gradient-to-r from-yellow-400 to-yellow-600 rounded-full my-2 mb-6" />
        {/* Filtros */}
        <div className="w-full px-4 mt-4 flex flex-col gap-4 overflow-y-auto">
          <div>
            <label className="block text-sm mb-1 font-semibold">Año:</label>
            <div className="flex flex-wrap gap-2">
              <button className={`px-2 py-1 rounded transition-colors duration-200 ${selectedYear === '' ? 'bg-blue-200 text-black' : 'bg-gray-200 text-black'} hover:bg-blue-300 focus:ring-2 focus:ring-yellow-400`} onClick={() => setSelectedYear('')}>Todos</button>
              {(years as string[]).map((y) => (
                <button key={y} className={`px-2 py-1 rounded transition-colors duration-200 ${selectedYear === y ? 'bg-blue-400 text-white' : 'bg-gray-200 text-black'} hover:bg-blue-300 focus:ring-2 focus:ring-yellow-400`} onClick={() => setSelectedYear(y)}>{y}</button>
              ))}
            </div>
          </div>
          <div>
            <label className="block text-sm mb-1 font-semibold">Departamento:</label>
            <select className="w-full px-2 py-1 rounded bg-gray-200 text-black focus:ring-2 focus:ring-yellow-400 transition-all" value={selectedDept} onChange={e => setSelectedDept(e.target.value)}>
              <option value="">Todos</option>
              {(depts as string[]).map((d) => <option key={d} value={d}>{d}</option>)}
            </select>
          </div>
          <div>
            <label className="block text-sm mb-1 font-semibold">Tipo:</label>
            <select className="w-full px-2 py-1 rounded bg-gray-200 text-black focus:ring-2 focus:ring-yellow-400 transition-all" value={selectedType} onChange={e => setSelectedType(e.target.value)}>
              <option value="">Todos</option>
              {(types as string[]).map((t) => <option key={t} value={t}>{t}</option>)}
            </select>
          </div>
          <div>
            <label className="block text-sm mb-1 font-semibold">Mes:</label>
            <select className="w-full px-2 py-1 rounded bg-gray-200 text-black focus:ring-2 focus:ring-yellow-400 transition-all" value={selectedMonth} onChange={e => setSelectedMonth(e.target.value)}>
              <option value="">Todos</option>
              {(months as string[]).map((m) => <option key={m} value={m}>{m}</option>)}
            </select>
          </div>
          <div>
            <label className="block text-sm mb-1 font-semibold">Costo:</label>
            <select className="w-full px-2 py-1 rounded bg-gray-200 text-black focus:ring-2 focus:ring-yellow-400 transition-all" value={selectedCost} onChange={e => setSelectedCost(e.target.value)}>
              <option value="">Todos</option>
              <option value="Bajo">Bajo</option>
              <option value="Medio">Medio</option>
              <option value="Alto">Alto</option>
            </select>
          </div>
        </div>
      </aside>
      {/* Botón hamburguesa para abrir sidebar en móvil */}
      <button className="fixed top-4 left-4 z-40 md:hidden bg-[#232323] text-white p-2 rounded-full shadow-lg" onClick={() => setSidebarOpen(true)}>
        <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth={1.5} stroke="currentColor" className="w-7 h-7">
          <path strokeLinecap="round" strokeLinejoin="round" d="M3.75 6.75h16.5M3.75 12h16.5m-16.5 5.25h16.5" />
        </svg>
      </button>
      {/* Main Panel */}
      <main className="flex-1 bg-gray-100 p-4 md:p-8 overflow-auto min-h-screen text-black">
        <div className="max-w-6xl mx-auto">
          {/* Título y fuente */}
          <div className="mb-2">
            <h1 className="text-2xl md:text-3xl font-bold text-left text-black">Fuente: Barras continentes - Datos actualizados a ENE-2025 (p) Datos preliminares</h1>
          </div>
          {/* Resumen central */}
          <div className="flex justify-center my-6">
            <div className="bg-[#6c6c6c] rounded shadow-lg px-4 md:px-8 py-6 flex flex-col items-center w-full max-w-xl">
              <div className="bg-yellow-400 w-full h-3 mb-2 rounded" />
              <div className="text-white text-lg font-semibold text-center">EXPORTACIONES DE BOLIVIA 2025</div>
              <div className="text-white text-center text-sm">Fuente: INE - Datos actualizados a ENE - 2025<br />Nota: No incluye reexportaciones ni efectos personales</div>
            </div>
          </div>
          {/* Gráficas */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
            {/* 1. Valor FOB USD por Mes */}
            <div className="bg-white p-4 md:p-6 rounded-lg shadow-lg text-black">
              <h2 className="text-lg md:text-xl font-semibold mb-4">Valor FOB USD por Mes</h2>
              <Line options={{
                ...baseOptions,
                plugins: {
                  ...baseOptions.plugins,
                  title: { display: true, text: 'Valor FOB USD por Mes' },
                },
              }} data={{labels: labelsFobMes, datasets:[{label:'Valor FOB USD', data: valuesFobMes, borderColor:'rgb(75,192,192)', backgroundColor:'rgba(75,192,192,0.5)', tension:0.4, fill:true}]}} />
            </div>
            {/* 2. Peso Bruto Kg por Mes */}
            <div className="bg-white p-4 md:p-6 rounded-lg shadow-lg text-black">
              <h2 className="text-lg md:text-xl font-semibold mb-4">Peso Bruto Kg por Mes</h2>
              <Line options={{
                ...baseOptions,
                plugins: {
                  ...baseOptions.plugins,
                  title: { display: true, text: 'Peso Bruto Kg por Mes' },
                },
              }} data={{labels: labelsPesoMes, datasets:[{label:'Peso Bruto Kg', data: valuesPesoMes, borderColor:'rgb(255,99,132)', backgroundColor:'rgba(255,99,132,0.5)', tension:0.4, fill:true}]}} />
            </div>
            {/* 3. Valor FOB USD por Departamento */}
            <div className="bg-white p-4 md:p-6 rounded-lg shadow-lg text-black">
              <h2 className="text-lg md:text-xl font-semibold mb-4">Valor FOB USD por Departamento</h2>
              <Line
                options={{
                  ...baseOptions,
                  plugins: {
                    ...baseOptions.plugins,
                    title: { display: true, text: 'Valor FOB USD por Departamento' },
                    legend: { display: true, position: 'top' },
                  },
                }}
                data={{ labels: allLabelsFobDept, datasets: datasetsFobDept }}
              />
            </div>
            {/* 4. Valor FOB USD por Tipo */}
            <div className="bg-white p-4 md:p-6 rounded-lg shadow-lg text-black">
              <h2 className="text-lg md:text-xl font-semibold mb-4">Valor FOB USD por Tipo</h2>
              <Line options={{
                ...baseOptions,
                plugins: {
                  ...baseOptions.plugins,
                  title: { display: true, text: 'Valor FOB USD por Tipo' },
                },
              }} data={{labels: labelsFobTipo, datasets:[{label:'Valor FOB USD', data: valuesFobTipo, borderColor:'rgb(255,206,86)', backgroundColor:'rgba(255,206,86,0.5)', tension:0.4, fill:true}]}} />
            </div>
            {/* 5. Peso Bruto Kg por Departamento */}
            <div className="bg-white p-4 md:p-6 rounded-lg shadow-lg text-black">
              <h2 className="text-lg md:text-xl font-semibold mb-4">Peso Bruto Kg por Departamento</h2>
              <Line
                options={{
                  ...baseOptions,
                  plugins: {
                    ...baseOptions.plugins,
                    title: { display: true, text: 'Peso Bruto Kg por Departamento' },
                    legend: { display: true, position: 'top' },
                  },
                }}
                data={{ labels: allLabelsPesoDept, datasets: datasetsPesoDept }}
              />
            </div>
          </div>
          {/* SCATTER PLOTS */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-8 mt-8">
            {/* Por Mes */}
            <div className="bg-white p-4 md:p-6 rounded-lg shadow-lg text-black">
              <h2 className="text-lg md:text-xl font-semibold mb-2">Relación Volumen Exportado vs Precio por Tonelada (por Mes)</h2>
              <div className="text-sm mb-2">Correlación: {corrMes.toFixed(2)} (p-valor: {pvalMes.toExponential(5)})</div>
              <Scatter
                options={{
                  responsive: true,
                  plugins: {
                    legend: { display: false },
                    title: { display: false },
                  },
                  scales: {
                    x: { title: { display: true, text: 'Volumen Exportado (Toneladas)' } },
                    y: { title: { display: true, text: 'Precio por Tonelada ($us)' } },
                  },
                }}
                data={{
                  datasets: [
                    {
                      label: 'Datos',
                      data: scatterDataMes,
                      backgroundColor: 'rgba(37,99,235,0.4)',
                      pointRadius: 4,
                    },
                    {
                      label: 'Tendencia',
                      data: trendlineMes,
                      borderColor: 'rgba(255,0,0,0.7)',
                      borderWidth: 3,
                      pointRadius: 0,
                      fill: false,
                      order: 0,
                      showLine: true,
                    },
                  ],
                }}
              />
            </div>
            {/* Por Departamento */}
            <div className="bg-white p-4 md:p-6 rounded-lg shadow-lg text-black">
              <h2 className="text-lg md:text-xl font-semibold mb-2">Relación Volumen Exportado vs Precio por Tonelada (por Departamento)</h2>
              <div className="text-sm mb-2">Correlación: {corrDept.toFixed(2)} (p-valor: {pvalDept.toExponential(5)})</div>
              <Scatter
                options={{
                  responsive: true,
                  plugins: {
                    legend: { display: false },
                    title: { display: false },
                  },
                  scales: {
                    x: { title: { display: true, text: 'Volumen Exportado (Toneladas)' } },
                    y: { title: { display: true, text: 'Precio por Tonelada ($us)' } },
                  },
                }}
                data={{
                  datasets: [
                    {
                      label: 'Datos',
                      data: scatterDataDept,
                      backgroundColor: 'rgba(37,99,235,0.4)',
                      pointRadius: 4,
                    },
                    {
                      label: 'Tendencia',
                      data: trendlineDept,
                      borderColor: 'rgba(255,0,0,0.7)',
                      borderWidth: 3,
                      pointRadius: 0,
                      fill: false,
                      order: 0,
                      showLine: true,
                    },
                  ],
                }}
              />
            </div>
          </div>
          {/* Datos crudos */}
          <div className="mt-8 p-4 bg-white rounded-lg shadow-lg">
            <h2 className="text-xl font-semibold mb-4">Datos Crudos</h2>
            <div className="overflow-x-auto">
              <table className="min-w-full table-auto">
                <thead>
                  <tr className="bg-gray-100">
                    <th className="px-4 py-2">Año</th>
                    <th className="px-4 py-2">Mes</th>
                    <th className="px-4 py-2">Departamento</th>
                    <th className="px-4 py-2">Tipo</th>
                    <th className="px-4 py-2">Peso_Bruto_Kg</th>
                    <th className="px-4 py-2">Valor_FOB_USD</th>
                  </tr>
                </thead>
                <tbody>
                  {data.slice(0, 10).map((item: any, index: number) => (
                    <tr key={index} className="border-b">
                      <td className="px-4 py-2">{item.Año}</td>
                      <td className="px-4 py-2">{item.Mes}</td>
                      <td className="px-4 py-2">{item.Departamento}</td>
                      <td className="px-4 py-2">{item.Tipo}</td>
                      <td className="px-4 py-2">{item.Peso_Bruto_Kg}</td>
                      <td className="px-4 py-2">{item.Valor_FOB_USD}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </main>
    </div>
  );
}
