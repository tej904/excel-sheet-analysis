import { useMemo, useRef, useState } from 'react';
import { Activity, BarChart3, CheckCircle2, ChevronDown, FileSpreadsheet, FileUp, Download, FileText, Table2, UploadCloud, WandSparkles, X, Hash, Rows3 } from 'lucide-react';
import { Bar, BarChart, CartesianGrid, Cell, Line, LineChart, Pie, PieChart, ResponsiveContainer, Tooltip, XAxis, YAxis } from 'recharts';
import * as XLSX from 'xlsx';
import Papa from 'papaparse';
import { saveAs } from 'file-saver';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';

type RowData = Record<string, unknown>;
type Tab = 'Upload' | 'Analysis' | 'Visualization' | 'Export';
const COLORS = ['#5965e8','#16a67a','#f59e0b','#a855f7','#ec4899','#0ea5e9'];
const demo: RowData[] = [
 {Month:'Jan',Revenue:18500,Orders:142,Region:'North',Category:'Electronics'},
 {Month:'Feb',Revenue:22300,Orders:168,Region:'South',Category:'Home'},
 {Month:'Mar',Revenue:19800,Orders:151,Region:'East',Category:'Electronics'},
 {Month:'Apr',Revenue:26700,Orders:193,Region:'West',Category:'Fashion'},
 {Month:'May',Revenue:29400,Orders:216,Region:'North',Category:'Home'},
 {Month:'Jun',Revenue:31200,Orders:231,Region:'South',Category:'Electronics'},
 {Month:'Jul',Revenue:27800,Orders:204,Region:'East',Category:'Fashion'},
 {Month:'Aug',Revenue:35400,Orders:255,Region:'West',Category:'Home'}
];
const number = (v: unknown) => typeof v === 'number' ? Number.isFinite(v) : typeof v === 'string' && v.trim() !== '' && Number.isFinite(Number(v));
const fmt = (v: number) => new Intl.NumberFormat('en-IN',{maximumFractionDigits:2}).format(v);
function App() {
 const [rows,setRows]=useState<RowData[]>([]);
 const [fileName,setFileName]=useState('');
 const [tab,setTab]=useState<Tab>('Upload');
 const [xKey,setXKey]=useState(''); const [yKey,setYKey]=useState('');
 const [chartType,setChartType]=useState<'bar'|'line'|'pie'>('bar');
 const [notice,setNotice]=useState('');
 const [loading,setLoading]=useState(false);
 const [search,setSearch]=useState('');
 const [sortKey,setSortKey]=useState('');
 const [sortDirection,setSortDirection]=useState<'asc'|'desc'>('asc');
 const [page,setPage]=useState(1);
 const pageSize=10;
 const inputRef=useRef<HTMLInputElement>(null);
 const data=rows.length?rows:demo;
 const columns=useMemo(()=>Object.keys(data[0]||{}),[data]);
 const numeric=useMemo(()=>columns.filter(c=>data.some(r=>number(r[c]))),[columns,data]);
 const categorical=useMemo(()=>columns.filter(c=>!numeric.includes(c)),[columns,numeric]);
 const x=(columns.includes(xKey)?xKey:'')||categorical[0]||columns[0]||'';
 const y=(numeric.includes(yKey)?yKey:'')||numeric[0]||'';
 const stats=useMemo(()=>{
   const nums=numeric.map(key=>{const vals=data.map(r=>r[key]).filter(number).map(Number).sort((a,b)=>a-b);const sum=vals.reduce((a,b)=>a+b,0);return {key,count:vals.length,sum,avg:vals.length?sum/vals.length:0,median:vals.length?vals.length%2?vals[(vals.length-1)/2]:(vals[vals.length/2-1]+vals[vals.length/2])/2:0,min:vals[0]??0,max:vals[vals.length-1]??0};});
   const missing=data.reduce((n,r)=>n+columns.filter(c=>r[c]===null||r[c]===undefined||r[c]==='').length,0);
   return {nums,missing};
 },[data,numeric,columns]);
 const chartData=useMemo(()=>data.slice(0,100).map(r=>({name:String(r[x]??'Unknown'),value:number(r[y])?Number(r[y]):0})),[data,x,y]);
 const categoryCounts=useMemo(()=>{const m=new Map<string,number>();data.forEach(r=>{const k=String(r[x]??'Unknown');m.set(k,(m.get(k)??0)+1);});return [...m].map(([name,value])=>({name,value})).slice(0,12);},[data,x]);
 const isDemo=!rows.length;
 const filteredRows=useMemo(()=>{
  const query=search.trim().toLocaleLowerCase();
  const filtered=query?data.filter(row=>columns.some(column=>String(row[column]??'').toLocaleLowerCase().includes(query))):data;
  if(!sortKey)return filtered;
  return [...filtered].sort((a,b)=>{
   const left=a[sortKey],right=b[sortKey];
   const ln=Number(left),rn=Number(right);
   const numericValues=left!==''&&right!==''&&Number.isFinite(ln)&&Number.isFinite(rn);
   const comparison=numericValues?ln-rn:String(left??'').localeCompare(String(right??''),undefined,{numeric:true,sensitivity:'base'});
   return sortDirection==='asc'?comparison:-comparison;
  });
 },[data,columns,search,sortKey,sortDirection]);
 const pageCount=Math.max(1,Math.ceil(filteredRows.length/pageSize));
 const visibleRows=filteredRows.slice((page-1)*pageSize,page*pageSize);
 const upload=async(file?:File)=>{
  if(!file)return;
  setLoading(true);setNotice('');
  try {
   if(file.size===0)throw new Error('The selected file is empty.');
   if(file.size>10*1024*1024)throw new Error('File is larger than 10 MB. Please choose a smaller spreadsheet.');
   const ext=file.name.split('.').pop()?.toLowerCase();
   let parsed:RowData[]=[];
   if(ext==='csv'){
    const result=Papa.parse<RowData>(await file.text(),{header:true,skipEmptyLines:true,dynamicTyping:true});
    if(result.errors.length)throw new Error(result.errors[0].message);
    parsed=result.data;
   } else if(ext==='xlsx'||ext==='xls'){
    const workbook=XLSX.read(await file.arrayBuffer(),{type:'array'});
    const firstSheet=workbook.SheetNames[0];
    if(!firstSheet)throw new Error('The workbook does not contain a worksheet.');
    parsed=XLSX.utils.sheet_to_json<RowData>(workbook.Sheets[firstSheet],{defval:''});
   } else throw new Error('Unsupported file type. Please choose a CSV, XLSX or XLS file.');
   const headers=Object.keys(parsed[0]??{}).map(header=>header.trim());
   if(!parsed.length||!headers.length||headers.every(header=>!header))throw new Error('No tabular data with column headers was found.');
   if(parsed.length>100000)throw new Error('This demo supports up to 100,000 rows per upload.');
   const cleaned=parsed.map(row=>Object.fromEntries(Object.entries(row).map(([key,value])=>[key.trim(),value])));
   setRows(cleaned);setFileName(file.name);setTab('Analysis');setPage(1);setSearch('');setSortKey('');
   setNotice(`Loaded ${cleaned.length.toLocaleString()} rows successfully.`);
  }catch(e){setNotice(e instanceof Error?e.message:'Unable to read this file. Please check that it is a valid spreadsheet.');}
  finally{setLoading(false);if(inputRef.current)inputRef.current.value='';}
 };
 const downloadExcel=()=>{const ws=XLSX.utils.json_to_sheet(data);const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Data');XLSX.writeFile(wb,'analytics-export.xlsx');};
 const downloadCSV=()=>saveAs(new Blob([Papa.unparse(data)],{type:'text/csv;charset=utf-8'}),'analytics-export.csv');
 const downloadPDF=()=>{const doc=new jsPDF();doc.setFontSize(18);doc.text('Data Analytics Summary',14,18);doc.setFontSize(10);doc.text(`Dataset: ${fileName||'Sample dataset'} | Rows: ${data.length} | Columns: ${columns.length}`,14,27);autoTable(doc,{startY:34,head:[['Metric','Value']],body:[['Missing cells',String(stats.missing)],...stats.nums.map(s=>[s.key,`Average ${fmt(s.avg)} | Median ${fmt(s.median)} | Min ${fmt(s.min)} | Max ${fmt(s.max)}`])]});autoTable(doc,{startY:(doc as any).lastAutoTable.finalY+8,head:[columns],body:data.slice(0,25).map(r=>columns.map(c=>String(r[c]??'')))});doc.save('analytics-summary.pdf');};
 const loadDemo=()=>{setRows([]);setFileName('Sample sales dataset');setTab('Analysis');setNotice('Sample dataset loaded. Upload your own spreadsheet to analyze your data.');};
 const nav: {name:Tab;icon:any}[]=[{name:'Upload',icon:FileUp},{name:'Analysis',icon:Activity},{name:'Visualization',icon:BarChart3},{name:'Export',icon:Download}];
 return <div className="app-shell">
  <header className="topbar"><div className="brand"><span className="brand-icon"><FileSpreadsheet size={22}/></span><div><b>Excel Data Analytics Platform</b><small>Professional data analysis and visualization</small></div></div><div className="top-actions"><span className="privacy"><span/> Runs locally in your browser</span><button className="btn btn-light" onClick={()=>setTab('Export')}><Download size={16}/> Export</button></div></header>
  <nav className="tabs">{nav.map(({name,icon:Icon})=><button key={name} className={`tab ${tab===name?'active':''}`} onClick={()=>setTab(name)}><Icon size={17}/>{name}</button>)}</nav>
  <main className="main">
   {notice&&<div className="notice"><CheckCircle2 size={17}/>{notice}<button onClick={()=>setNotice('')} aria-label="Dismiss"><X size={16}/></button></div>}
   {tab==='Upload'&&<section className="upload-page"><div className="eyebrow"><WandSparkles size={15}/> TURN SPREADSHEETS INTO INSIGHTS</div><h1>Upload your Excel file</h1><p className="lead">Get started by uploading your spreadsheet to analyze data, create visualizations, and export insights.</p><div className="dropzone" onDragOver={e=>e.preventDefault()} onDrop={e=>{e.preventDefault();upload(e.dataTransfer.files[0]);}}><span className="upload-icon"><UploadCloud size={34}/></span><h3>Choose or drag your Excel file</h3><p>Supports .xlsx, .xls and .csv files · Maximum 10 MB</p><button className="btn btn-primary" onClick={()=>inputRef.current?.click()}>{loading?'Processing...':'Browse files'}</button><input ref={inputRef} type="file" accept=".xlsx,.xls,.csv" hidden onChange={e=>upload(e.target.files?.[0])}/></div><div className="feature-grid"><Feature icon={<FileSpreadsheet/>}title="Smart Analysis"desc="Automatic data type detection and statistical analysis of your Excel data."/><Feature icon={<BarChart3/>}title="Interactive Charts"desc="Create charts and visualizations with customizable chart settings."/><Feature icon={<Download/>}title="Export Options"desc="Export your analysis in multiple formats including Excel, CSV and PDF." /></div><button className="text-button" onClick={loadDemo}>Explore with sample data <ChevronDown size={15}/></button></section>}
   {tab==='Analysis'&&<><PageHeading title="Data analysis" sub={fileName||'Explore your dataset and statistical summary.'} action={<button className="btn btn-primary" onClick={()=>setTab('Upload')}><FileUp size={16}/> Upload another file</button>}/><div className="metric-grid"><Metric icon={<Rows3/>}label="Total rows"value={fmt(data.length)}/><Metric icon={<Table2/>}label="Total columns"value={fmt(columns.length)}/><Metric icon={<Hash/>}label="Numeric columns"value={fmt(numeric.length)}/><Metric icon={<Activity/>}label="Missing cells"value={fmt(stats.missing)}/></div><section className="panel"><div className="panel-head"><div><h2>Column statistics</h2><p>Automatically calculated for numeric columns</p></div><span className="pill">{isDemo?'Sample data':'Uploaded data'}</span></div>{stats.nums.length?<div className="table-wrap"><table><thead><tr><th>Column</th><th>Count</th><th>Average</th><th>Median</th><th>Minimum</th><th>Maximum</th></tr></thead><tbody>{stats.nums.map(s=><tr key={s.key}><td className="strong">{s.key}</td><td>{fmt(s.count)}</td><td>{fmt(s.avg)}</td><td>{fmt(s.median)}</td><td>{fmt(s.min)}</td><td>{fmt(s.max)}</td></tr>)}</tbody></table></div>:<Empty text="No numeric columns were detected in this dataset."/>}</section><section className="panel"><div className="panel-head"><div><h2>Data explorer</h2><p>Search, sort and browse your dataset · {filteredRows.length.toLocaleString()} matching rows</p></div></div><div className="table-tools"><input aria-label="Search dataset" type="search" placeholder="Search all columns..." value={search} onChange={e=>{setSearch(e.target.value);setPage(1);}}/><select aria-label="Sort rows by column" value={sortKey} onChange={e=>{setSortKey(e.target.value);setPage(1);}}><option value="">Default order</option>{columns.map(c=><option key={c} value={c}>Sort by {c}</option>)}</select><button className="btn btn-light" onClick={()=>setSortDirection(current=>current==='asc'?'desc':'asc')} disabled={!sortKey}>Sort {sortDirection==='asc'?'↑':'↓'}</button></div><div className="table-wrap"><table><thead><tr>{columns.map(c=><th key={c}>{c}</th>)}</tr></thead><tbody>{visibleRows.map((r,i)=><tr key={i}>{columns.map(c=><td key={c}>{String(r[c]??'—')}</td>)}</tr>)}</tbody></table>{visibleRows.length===0&&<Empty text="No rows match your search. Try a different term."/>}</div><div className="pagination"><span>Page {page} of {pageCount}</span><div><button className="btn btn-light" disabled={page<=1} onClick={()=>setPage(current=>Math.max(1,current-1))}>Previous</button><button className="btn btn-light" disabled={page>=pageCount} onClick={()=>setPage(current=>Math.min(pageCount,current+1))}>Next</button></div></div></section></>}
   {tab==='Visualization'&&<><PageHeading title="Data visualization" sub="Build charts by choosing the columns you want to explore."/><section className="panel controls"><div className="field"><label>Category / X-axis</label><select value={x} onChange={e=>setXKey(e.target.value)}>{columns.map(c=><option key={c}>{c}</option>)}</select></div><div className="field"><label>Numeric value / Y-axis</label><select value={y} onChange={e=>setYKey(e.target.value)}>{numeric.map(c=><option key={c}>{c}</option>)}</select></div><div className="field"><label>Chart type</label><select value={chartType} onChange={e=>setChartType(e.target.value as any)}><option value="bar">Bar chart</option><option value="line">Line chart</option><option value="pie">Pie chart</option></select></div></section><section className="panel chart-panel"><div className="panel-head"><div><h2>{y} by {x}</h2><p>Based on the selected columns</p></div><span className="pill">Interactive chart</span></div>{numeric.length? <div className="chart-area"><ResponsiveContainer width="100%" height="100%">{chartType==='bar'?<BarChart data={chartData}><CartesianGrid strokeDasharray="3 3" vertical={false}/><XAxis dataKey="name"/><YAxis/><Tooltip/><Bar dataKey="value" radius={[7,7,0,0]}>{chartData.map((_,i)=><Cell key={i} fill={COLORS[i%COLORS.length]}/>)}</Bar></BarChart>:chartType==='line'?<LineChart data={chartData}><CartesianGrid strokeDasharray="3 3" vertical={false}/><XAxis dataKey="name"/><YAxis/><Tooltip/><Line type="monotone" dataKey="value" stroke="#5965e8" strokeWidth={3} dot={{r:4}}/></LineChart>:<PieChart><Pie data={categoryCounts} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={130} label>{categoryCounts.map((_,i)=><Cell key={i} fill={COLORS[i%COLORS.length]}/>)}</Pie><Tooltip/></PieChart>}</ResponsiveContainer></div>:<Empty text="Upload a dataset containing at least one numeric column to create a chart."/>}</section></>}
   {tab==='Export'&&<><PageHeading title="Export your insights" sub="Download your source data or a shareable summary report."/><div className="export-grid"><ExportCard icon={<FileSpreadsheet/>}title="Excel workbook"desc="Download your dataset as an .xlsx workbook."button="Export Excel"onClick={downloadExcel}/><ExportCard icon={<Table2/>}title="CSV data"desc="Export a lightweight comma-separated file."button="Export CSV"onClick={downloadCSV}/><ExportCard icon={<FileText/>}title="PDF summary report"desc="Download key statistics and a preview of your data."button="Export PDF"onClick={downloadPDF}/></div><section className="panel"><h2>Report contents</h2><ul className="check-list"><li><CheckCircle2/> Dataset dimensions and missing-cell count</li><li><CheckCircle2/> Average, median, minimum and maximum for numeric columns</li><li><CheckCircle2/> Preview of the first 25 records</li></ul></section></>}
   <footer>Excel Data Analytics Platform <span>•</span> Built for spreadsheet-driven insights</footer>
  </main>
 </div>;
}
function Feature({icon,title,desc}:{icon:any,title:string,desc:string}){return <div className="feature-card"><span>{icon}</span><h3>{title}</h3><p>{desc}</p></div>}
function Metric({icon,label,value}:{icon:any,label:string,value:string}){return <div className="metric"><span className="metric-icon">{icon}</span><div><small>{label}</small><strong>{value}</strong></div></div>}
function PageHeading({title,sub,action}:{title:string,sub:string,action?:any}){return <div className="page-heading"><div><h1>{title}</h1><p>{sub}</p></div>{action}</div>}
function Empty({text}:{text:string}){return <div className="empty">{text}</div>}
function ExportCard({icon,title,desc,button,onClick}:{icon:any,title:string,desc:string,button:string,onClick:()=>void}){return <div className="export-card"><span className="export-icon">{icon}</span><h3>{title}</h3><p>{desc}</p><button className="btn btn-primary" onClick={onClick}><Download size={16}/>{button}</button></div>}
export default App;