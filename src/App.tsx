import { useEffect, useRef, useState, type ReactNode } from 'react'
import readXlsxFile from 'read-excel-file'
import Papa from 'papaparse'

type IconName = 'file' | 'chart' | 'logo' | 'arrow' | 'chevron'
type Status = 'Cerrado' | 'Abierto' | 'Pendiente'
type RecordQC = { id: string; company: string; crew: string; work: string; status: string; closure: string; period: string; errors: number; raw: string[] }
type Base = { name: string; records: RecordQC[]; example: boolean; headers: string[]; qcSchema: boolean }
type Review = { name: string; records: RecordQC[]; duplicates: number; missingOptional: string[]; headers: string[]; qcSchema: boolean }
type Page = 'upload' | 'dashboard'

const panel = 'rounded-[14px] border border-line bg-white'
const primary = 'inline-flex min-h-11 items-center justify-center rounded-lg bg-accent px-6 text-sm font-semibold text-white hover:bg-[#7d2e3b] disabled:cursor-not-allowed disabled:bg-muted'
const secondary = 'inline-flex min-h-11 items-center justify-center gap-2 rounded-lg border border-line bg-white px-5 text-sm font-semibold text-accent hover:bg-rosewash'
const tones = ['#963b49', '#c77483', '#e7b6bf']
const statuses = ['Cerrado', 'Abierto', 'Pendiente'] as const
const number = new Intl.NumberFormat('es')
const nav = [{ page: 'upload', label: 'Cargar Excel', icon: 'file', href: '#cargar-excel' }, { page: 'dashboard', label: 'Visualizar datos', icon: 'chart', href: '#visualizar-datos' }] as const

function Icon({ name, size = 20 }: { name: IconName; size?: number }) {
  return <svg aria-hidden="true" width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" className="shrink-0">
    {name === 'file' && <><rect x="5" y="2.5" width="14" height="19" rx="2" /><path d="M8.5 8h7m-7 4h7m-7 4h5" /></>}
    {(name === 'chart' || name === 'logo') && <path strokeWidth="3.2" d={name === 'logo' ? 'M5 18v-5m7 5V5m7 13v-8' : 'M5 19v-6m7 6V5m7 14v-9'} />}
    {name === 'arrow' && <path d="M4 12h15m-6-6 6 6-6 6" />}
    {name === 'chevron' && <path d="m6 9 6 6 6-6" />}
  </svg>
}

function makeExample(): Base {
  const now = new Date()
  const records = Array.from({ length: 240 }, (_, i): RecordQC => {
    const id = i + 1
    const companyIndex = i % 4
    const date = new Date(now.getFullYear(), now.getMonth() - Math.floor(i / 80), 1)
    return {
      id: `QC-${String(id).padStart(4, '0')}`, company: `Empresa ${'ABCD'[companyIndex]}`,
      crew: `Cuadrilla ${String(i % 8 + 1).padStart(2, '0')}`, work: i % 3 === 1 ? 'Instalación' : 'Implementación',
      status: i < 144 ? 'Cerrado' : i < 204 ? 'Abierto' : 'Pendiente',
      closure: id >= 218 && id <= 237 && id !== 219 && id !== 220 ? 'Sin cerrar' : 'Cerrado',
      period: `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`, errors: Math.floor(i / 4) < [28, 21, 16, 11][companyIndex] ? 1 : 0,
      raw: ['QC-' + String(id).padStart(4, '0'), 'Empresa ' + 'ABCD'[companyIndex], 'Cuadrilla ' + String(i % 8 + 1).padStart(2, '0'), i % 3 === 1 ? 'Instalación' : 'Implementación', i < 144 ? 'Cerrado' : i < 204 ? 'Abierto' : 'Pendiente', id >= 218 && id <= 237 && id !== 219 && id !== 220 ? 'Sin cerrar' : 'Cerrado', String(date.getFullYear()) + '-' + String(date.getMonth() + 1).padStart(2, '0'), String(Math.floor(i / 4) < [28, 21, 16, 11][companyIndex] ? 1 : 0)],
    }
  })
  for (const [id, company, crew, work] of [[218, 'A', '03', 'Implementación'], [227, 'B', '07', 'Instalación'], [234, 'C', '02', 'Implementación']] as const) {
    Object.assign(records[id - 1], { company: `Empresa ${company}`, crew: `Cuadrilla ${crew}`, work })
  }
  for (const id of [227, 234]) records[id - 1].status = 'Abierto'
  for (const id of [203, 204]) records[id - 1].status = 'Pendiente'
  for (const row of records) row.raw = [row.id, row.company, row.crew, row.work, row.status, row.closure, row.period, String(row.errors)]
  records.sort((a, b) => {
    const order = ['QC-0218', 'QC-0227', 'QC-0234']
    const rank = (id: string) => order.includes(id) ? order.indexOf(id) : 3
    return rank(a.id) - rank(b.id)
  })
  return { name: 'seguimiento_qc.xlsx', records, example: true, qcSchema: true, headers: ['ID de QC', 'Empresa', 'Cuadrilla', 'Tipo de trabajo', 'Estado QC', 'Cierre ISDP', 'Periodo', 'Errores'] }
}

const normalize = (value: unknown) => String(value ?? '').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]/g, '')
const columns = {
  id: ['id de qc', 'id qc', 'id'], company: ['empresa'], crew: ['cuadrilla'], work: ['tipo de trabajo', 'tipo trabajo', 'trabajo'],
  status: ['estado qc', 'estado'], closure: ['cierre isdp', 'isdp'], period: ['periodo', 'fecha', 'fecha qc'], errors: ['errores', 'error', 'cantidad de errores'],
}
const columnLabels = ['ID de QC', 'Empresa', 'Cuadrilla', 'Tipo de trabajo', 'Estado QC', 'Cierre ISDP']

function readPeriod(value: unknown) {
  if (value instanceof Date) return value.toISOString().slice(0, 7)
  const text = String(value ?? '').trim()
  const match = text.match(/^(\d{4})[-/](\d{1,2})(?:[-/]\d{1,2})?$/) ?? text.match(/^(?:\d{1,2}[/.-])?(\d{1,2})[/.-](\d{4})$/)
  if (!match) return text
  const [year, month] = match[1].length === 4 ? [match[1], match[2]] : [match[2], match[1]]
  return `${year}-${month.padStart(2, '0')}`
}

async function parseFile(file: File): Promise<Review> {
  let rows: unknown[][]
  if (/\.xlsx$/i.test(file.name)) rows = await readXlsxFile(file)
  else if (/\.csv$/i.test(file.name)) {
    const csv = Papa.parse<string[]>(await file.text(), { skipEmptyLines: 'greedy' })
    if (csv.errors.some(error => error.type === 'Quotes')) throw new Error('El CSV contiene comillas sin cerrar. Corrige el archivo e inténtalo de nuevo.')
    rows = csv.data
  } else throw new Error('Selecciona un archivo con formato .xlsx o .csv.')
  const sourceHeaders = (rows[0] ?? []).map((cell, index) => String(cell ?? '').trim() || 'Columna ' + (index + 1))
  const headers = sourceHeaders.map(normalize)
  const keys = Object.keys(columns) as (keyof typeof columns)[]
  const indexes = keys.map(key => headers.findIndex(header => columns[key].some(alias => normalize(alias) === header)))
  if (!sourceHeaders.length) throw new Error('El archivo no contiene encabezados.')
  const records = new Map<string, RecordQC>()
  const missingOptional = (['period', 'errors'] as const).filter(key => indexes[keys.indexOf(key)] === -1).map(key => key === 'period' ? 'Periodo' : 'Errores')
  const idColumn = indexes[keys.indexOf('id')]
  let duplicates = 0
  for (const [i, row] of rows.slice(1).entries()) {
    if (!row.some(cell => String(cell ?? '').trim())) continue
    const value = (key: keyof typeof columns) => {
      const index = indexes[keys.indexOf(key)]
      return index === -1 ? '' : String(row[index] ?? '').trim()
    }
    const id = value('id') || 'Fila ' + (i + 2)
    const company = value('company')
    const crew = value('crew')
    const work = value('work')
    const state = value('status')
    const closing = value('closure')
    const normalizedStatus = statuses.find(item => normalize(item) === normalize(state) || normalize(item) + 's' === normalize(state)) ?? ''
    const closureKey = normalize(closing)
    const closure = ['cerrado', 'cerrada', 'si', 'completado', 'completada'].includes(closureKey) ? 'Cerrado'
      : ['sincerrar', 'abierto', 'abierta', 'pendiente', 'no', 'nocerrado', 'nocerrada'].includes(closureKey) ? 'Sin cerrar' : closing
    const errorText = value('errors')
    const rawErrors = errorText ? Number(errorText.replace(',', '.')) : 0
    const errors = Number.isFinite(rawErrors) && rawErrors >= 0 ? rawErrors : 0
    const key = idColumn === -1 ? 'row-' + i : id.toUpperCase()
    if (records.has(key)) duplicates++
    records.set(key, {
      id, company, crew, work, status: normalizedStatus, closure, period: readPeriod(indexes[keys.indexOf('period')] === -1 ? '' : row[indexes[keys.indexOf('period')]]), errors,
      raw: sourceHeaders.map((_, column) => { const cell = row[column]; return cell instanceof Date ? cell.toLocaleDateString('es') : String(cell ?? '') }),
    })
  }
  const qcSchema = ['status', 'closure', 'errors'].some(key => indexes[keys.indexOf(key as keyof typeof columns)] !== -1)
  if (!records.size) throw new Error('El archivo no contiene registros de QC.')
  return { name: file.name, records: [...records.values()], duplicates, missingOptional, headers: sourceHeaders, qcSchema }
}

function Badge({ children }: { children: ReactNode }) {
  return <span className="inline-flex w-fit shrink-0 items-center rounded-full bg-rosebadge px-3 py-1 text-xs font-semibold text-accent">{children}</span>
}

function Heading({ title, children, aside }: { title: string; children: ReactNode; aside?: ReactNode }) {
  return <div className="mb-5 flex flex-wrap items-end justify-between gap-x-5 gap-y-3 sm:mb-6">
    <div>
      <p className="mb-3 text-xs font-bold tracking-[.045em] text-accent">CONTROL DE CALIDAD / HUAWEI</p>
      <h1 className="text-[34px] leading-[1.08] font-bold tracking-[-.042em] lg:text-[40px]">{title}</h1>
      <p className="mt-2 text-sm leading-relaxed text-muted lg:text-base">{children}</p>
    </div>
    {aside}
  </div>
}

const steps = [
  ['Validar columnas', 'Comprueba que el Excel tenga los campos necesarios para el seguimiento de QC.'],
  ['Detectar duplicados', 'Compara los registros por ID de QC para evitar que un mismo caso se cuente dos veces.'],
  ['Revisar cambios', 'Revisa el archivo y confirma para reemplazar la base actual.'],
]

function Upload({ base, onImport }: { base: Base; onImport: (base: Base) => void }) {
  const [review, setReview] = useState<Review | null>(null)
  const [error, setError] = useState('')
  const [busy, setBusy] = useState(false)
  const [drag, setDrag] = useState(false)
  const [notice, setNotice] = useState('')
  const input = useRef<HTMLInputElement>(null)
  const reviewing = useRef<HTMLHeadingElement>(null)
  const request = useRef(0)
  useEffect(() => { if (review) reviewing.current?.focus() }, [review])
  async function select(file?: File) {
    if (!file) return
    const token = ++request.current
    setBusy(true); setReview(null); setError(''); setNotice('')
    try {
      const result = await parseFile(file)
      if (token === request.current) setReview(result)
    } catch (problem) {
      if (token === request.current) setError(problem instanceof Error ? problem.message : 'No se pudo leer el archivo.')
    } finally {
      if (token === request.current) setBusy(false)
    }
  }
  function confirm() {
    if (!review) return
    onImport({ records: review.records, name: review.name, example: false, headers: review.headers, qcSchema: review.qcSchema })
    setReview(null)
    setNotice(`Importación confirmada. La base contiene ${number.format(review.records.length)} registros de QC.`)
    requestAnimationFrame(() => document.getElementById('import-result')?.focus())
  }
  return <>
    <Heading title="Cargar Excel">Cada archivo confirmado reemplaza la base actual con sus registros de QC.</Heading>
    <div className="grid gap-5 lg:grid-cols-[1.75fr_1fr] 2xl:gap-6">
      <section className={`${panel} min-w-0 p-5 lg:p-6`}>
        <h2 className="text-xl font-semibold tracking-tight">Importar registros</h2>
        <div onDragOver={event => { event.preventDefault(); setDrag(true) }} onDragLeave={() => setDrag(false)} onDrop={event => { event.preventDefault(); setDrag(false); void select(event.dataTransfer.files[0]) }} className={`mt-5 flex min-h-[230px] flex-col items-center justify-center rounded-[12px] border border-dashed px-4 py-5 text-center ${drag ? 'border-accent bg-rosebadge' : 'border-[#dea4ae] bg-rosewash'}`}>
          <span className="mb-3 grid size-12 place-items-center rounded-xl bg-rosebadge text-accent"><Icon name="file" size={26} /></span>
          <p className="text-lg font-semibold tracking-tight">Arrastra tu archivo hasta aquí</p>
          <p className="mt-1 text-muted">o búscalo en tu computadora</p>
          <input ref={input} type="file" accept=".xlsx,.csv" className="hidden" onChange={event => { void select(event.currentTarget.files?.[0]); event.currentTarget.value = '' }} />
          <button type="button" className={`${primary} mt-3`} onClick={() => input.current?.click()} disabled={busy}>{busy ? 'Leyendo archivo…' : 'Seleccionar archivo'}</button>
          <p className="mt-3 text-muted">Formatos admitidos: .xlsx y .csv</p>
        </div>
        <p className="mt-5 text-muted">Revisa los datos antes de reemplazar la base actual.</p>
        {error && <p role="alert" className="mt-3 rounded-lg bg-rosewash p-3 font-medium text-accent">{error}</p>}
      </section>
      <section className={`${panel} min-w-0 p-5 lg:p-6`}>
        <p className="mb-2.5 text-xs font-bold tracking-wide text-accent">ANTES DE CONFIRMAR</p>
        <h2 ref={reviewing} tabIndex={-1} className="text-xl font-semibold tracking-tight">Revisión de la importación</h2>
        {review ? <div className="mt-4">
          <p className="break-all font-semibold">{review.name}</p>
          <dl className="my-3 divide-y divide-line">
            {[[review.records.length, 'Registros que se cargarán'], [review.duplicates, 'IDs duplicados'], [review.missingOptional.length, 'Columnas opcionales ausentes']].map(([count, label]) => <div key={label} className="flex justify-between gap-2 py-2"><dt className="text-muted">{label}</dt><dd className="font-semibold">{count}</dd></div>)}
          </dl>
          {review.duplicates > 0 && <p className="mb-2 text-muted">Se conserva la última fila de cada ID duplicado.</p>}
          {review.missingOptional.length > 0 && <p className="mb-2 text-muted">No se encontraron estas columnas opcionales: {review.missingOptional.join(', ')}. Se usarán valores vacíos o cero.</p>}
          <p className="mb-3 font-medium text-accent">Al confirmar, el archivo sustituirá toda la base actual.</p>
          <div className="flex flex-wrap gap-2"><button className={primary} onClick={confirm}>Confirmar importación</button><button className={secondary} onClick={() => { setReview(null); input.current?.parentElement?.querySelector('button')?.focus() }}>Cancelar</button></div>
        </div> : <ol className="mt-3 divide-y divide-line">
          {steps.map(([title, text], index) => <li key={title} className="flex gap-3 py-4">
            <span className="grid size-8 shrink-0 place-items-center rounded-lg bg-rosebadge text-xs font-semibold text-accent">0{index + 1}</span>
            <div><h3 className="font-semibold">{title}</h3><p className="mt-1 leading-snug text-muted">{text}</p></div>
          </li>)}
        </ol>}
      </section>
    </div>
    {notice && <p id="import-result" tabIndex={-1} role="status" className="mt-4 rounded-lg border border-line bg-rosewash p-3 font-medium text-accent">{notice}</p>}
    <section className={`${panel} mt-5 p-5 lg:p-6`}>
      <div className="flex flex-wrap items-center gap-3 border-b border-line pb-3"><h2 className="text-xl font-semibold tracking-tight">Base actual</h2>{base.example && <Badge>DATOS DE EJEMPLO</Badge>}</div>
      <div className="flex flex-wrap items-center justify-between gap-3 pt-4">
        <div className="flex min-w-0 items-center gap-3.5"><span className="grid size-10 shrink-0 place-items-center rounded-lg bg-rosewash text-accent"><Icon name="file" /></span><div className="min-w-0"><p className="break-all font-semibold">{base.name}</p><p className="mt-1 text-muted">{number.format(base.records.length)} registros de QC</p></div></div>
        <a className={secondary} href="#visualizar-datos">Ver panel <Icon name="arrow" size={16} /></a>
      </div>
    </section>
  </>
}

const filters = [
  ['period', 'Periodo', 'Todo el periodo'], ['company', 'Empresa', 'Todas'], ['crew', 'Cuadrilla', 'Todas'],
  ['work', 'Tipo de trabajo', 'Todos'], ['status', 'Estado QC', 'Todos'], ['closure', 'Cierre ISDP', 'Todos'],
] as const
const monthFormat = new Intl.DateTimeFormat('es', { month: 'long', year: 'numeric' })
function periodLabel(value: string) {
  const match = value.match(/^(\d{4})-(0[1-9]|1[0-2])$/)
  return match ? monthFormat.format(new Date(Number(match[1]), Number(match[2]) - 1, 1)) : value
}
function numericValue(value: string): number | null {
  let text = value.trim().replaceAll(' ', '')
  if (!text) return null
  if (text.includes(',') && text.includes('.')) text = text.replaceAll('.', '').replace(',', '.')
  else text = text.replace(',', '.')
  const parsed = Number(text)
  return Number.isFinite(parsed) ? parsed : null
}
const chartColors = ['#963b49', '#c77483', '#e7b6bf', '#795c8d', '#d59561', '#71928a', '#d0a83d', '#6180a3', '#bb6e4b', '#6c8290']

function Dashboard({ base }: { base: Base }) {
  const [selected, setSelected] = useState<Partial<Record<(typeof filters)[number][0], string>>>({})
  const [group, setGroup] = useState<'company' | 'crew'>('company')
  const [expanded, setExpanded] = useState(false)
  const [recordsExpanded, setRecordsExpanded] = useState(false)
  const [analysisColumn, setAnalysisColumn] = useState(0)
  const [chartType, setChartType] = useState<'bar' | 'pie'>('bar')
  const records = base.records.filter(row => filters.every(([key]) => !selected[key] || row[key] === selected[key]))
  const counts = statuses.map(status => records.filter(row => row.status === status).length)
  const pending = records.filter(row => row.closure === 'Sin cerrar')
  const columnIndex = Math.max(0, Math.min(analysisColumn, base.headers.length - 1))
  const columnValues = records.map(row => row.raw[columnIndex]?.trim() ?? '').filter(Boolean)
  const frequencies = new Map<string, number>()
  for (const value of columnValues) frequencies.set(value, (frequencies.get(value) ?? 0) + 1)
  const allCategories = [...frequencies].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], 'es', { numeric: true }))
  const visibleCategories = allCategories
  const numericValues = columnValues.map(numericValue)
  const allNumeric = columnValues.length > 0 && numericValues.every(value => value !== null)
  const numericTotal = allNumeric ? numericValues.reduce<number>((sum, value) => sum + (value ?? 0), 0) : 0
  const pieGradient = (() => {
    let start = 0
    return 'conic-gradient(' + visibleCategories.map(([, count], index) => {
      const end = start + (columnValues.length ? count * 360 / columnValues.length : 0)
      const slice = chartColors[index % chartColors.length] + ' ' + start + 'deg ' + end + 'deg'
      start = end
      return slice
    }).join(', ') + ')'
  })()
  const percent = (value: number) => records.length ? Math.round(value * 100 / records.length) : 0
  const metrics = [
    ['Total de QC', records.length, 'Registros en la base'], ['QC cerrados', counts[0], `${percent(counts[0])} % del total`],
    ['QC abiertos', counts[1], `${percent(counts[1])} % del total`], ['QC pendientes', counts[2], `${percent(counts[2])} % del total`],
    ['Pendientes en ISDP', pending.length, 'Reportes por cerrar'],
  ] as const
  const grouped = new Map<string, number>()
  for (const row of records) grouped.set(row[group], (grouped.get(row[group]) ?? 0) + row.errors)
  const bars = [...grouped].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], 'es'))
  const scale = Math.max(3, Math.ceil((bars[0]?.[1] ?? 0) / 3 / 5) * 15)
  let progress = 0

  return <>
    <Heading title={base.qcSchema ? 'Panel de calidad' : 'Panel de estadísticas'} aside={<div className="flex min-w-0 flex-wrap items-center gap-x-4 gap-y-2 text-muted sm:flex-col sm:items-end">{base.example && <Badge>DATOS DE EJEMPLO</Badge>}<p className="break-all">Fuente: {base.name}</p></div>}>{base.qcSchema ? 'Seguimiento de QC, errores de ejecución y cierres pendientes en ISDP.' : 'Explora y compara los valores de cualquier columna de tu archivo.'}</Heading>
    {base.qcSchema && <section aria-label="Filtros del panel" className={`${panel} grid grid-cols-2 items-end gap-2.5 p-3 md:grid-cols-3 xl:grid-cols-[repeat(6,minmax(0,1fr))_auto]`}>
      {filters.map(([key, label, fallback]) => {
        const options = [...new Set(base.records.map(row => row[key]).filter(Boolean))].sort((a, b) => key === 'period' ? b.localeCompare(a) : a.localeCompare(b, 'es', { numeric: true }))
        return <label key={key} className="grid min-w-0 gap-1 font-medium text-muted">{label}
          <span className="relative grid"><select value={selected[key] ?? ''} onChange={event => { setSelected({ ...selected, [key]: event.target.value }); setExpanded(false); setRecordsExpanded(false) }} className="min-h-11 w-full min-w-0 appearance-none truncate rounded-lg border border-line bg-white px-2.5 pr-7 font-medium text-ink hover:border-[#c6929c]">
            <option value="">{fallback}</option>{options.map(value => <option value={value} key={value}>{key === 'period' ? periodLabel(value) : value}</option>)}
          </select><span className="pointer-events-none absolute top-1/2 right-2 -translate-y-1/2 text-muted"><Icon name="chevron" size={14} /></span></span>
        </label>
      })}
      <button onClick={() => { setSelected({}); setExpanded(false); setRecordsExpanded(false) }} className="min-h-11 rounded-lg px-2 font-semibold text-accent hover:bg-rosewash">Restablecer</button>
    </section>}
    {base.qcSchema && <div className="mt-4 grid grid-cols-2 gap-2.5 sm:grid-cols-3 xl:grid-cols-5">
      {metrics.map(([label, value, detail], i) => <div key={label} className={`${panel} p-3.5 ${i === 0 ? 'border-[#eac4cb] bg-rosewash text-accent' : ''}`}>
        <p className={`font-semibold ${i === 0 ? '' : 'text-muted'}`}>{label}</p>
        <p className="mt-1 text-[31px] leading-none font-bold tracking-tight tabular-nums">{number.format(value)}</p>
        <p className="mt-2 text-muted">{detail}</p>
      </div>)}
    </div>}
    <section className={panel + ' mt-5 min-w-0 p-4 lg:p-5'}>
      <div className="flex flex-wrap items-end justify-between gap-3">
        <div><h2 className="text-xl font-semibold tracking-tight">Estadísticas por columna</h2><p className="mt-1 text-muted">Cuenta categorías, compara valores y calcula resumen numérico.</p></div>
        <label className="grid min-w-[220px] gap-1 font-medium text-muted">Columna a analizar
          <select value={columnIndex} onChange={event => setAnalysisColumn(Number(event.target.value))} className="min-h-11 rounded-lg border border-line bg-white px-3 text-ink">
            {base.headers.map((header, index) => <option value={index} key={index}>{header || 'Columna ' + (index + 1)}</option>)}
          </select>
        </label>
      </div>
      <div className="mt-4 grid grid-cols-2 gap-2.5 lg:grid-cols-4">
        <div className={panel + ' p-3'}><p className="text-muted">Filas filtradas</p><p className="mt-1 text-2xl font-bold tabular-nums">{number.format(records.length)}</p></div>
        <div className={panel + ' p-3'}><p className="text-muted">Valores no vacíos</p><p className="mt-1 text-2xl font-bold tabular-nums">{number.format(columnValues.length)}</p></div>
        <div className={panel + ' p-3'}><p className="text-muted">Valores distintos</p><p className="mt-1 text-2xl font-bold tabular-nums">{number.format(frequencies.size)}</p></div>
        <div className={panel + ' p-3'}><p className="text-muted">{allNumeric ? 'Suma / promedio' : 'Valor más frecuente'}</p><p className="mt-1 break-words text-lg font-bold tabular-nums">{allNumeric ? number.format(numericTotal) + ' / ' + number.format(numericTotal / numericValues.length) : (allCategories[0]?.[0] ?? '—')}</p></div>
      </div>
      <div className="mt-4 flex flex-wrap items-center justify-between gap-3">
        <h3 className="font-semibold">Distribución de {base.headers[columnIndex] ?? 'valores'}</h3>
        <div role="group" aria-label="Tipo de gráfico" className="flex rounded-lg border border-line bg-canvas p-0.5">
          <button type="button" aria-pressed={chartType === 'bar'} onClick={() => setChartType('bar')} className={'min-h-10 rounded-md px-3 text-sm font-semibold ' + (chartType === 'bar' ? 'bg-rosebadge text-accent' : 'text-muted')}>Barras</button>
          <button type="button" aria-pressed={chartType === 'pie'} onClick={() => setChartType('pie')} className={'min-h-10 rounded-md px-3 text-sm font-semibold ' + (chartType === 'pie' ? 'bg-rosebadge text-accent' : 'text-muted')}>Pastel</button>
        </div>
      </div>
      {!columnValues.length ? <p className="mt-4 rounded-lg bg-canvas p-3 text-muted">Esta columna no tiene valores en los registros filtrados.</p> : chartType === 'pie' ? <div className="mt-4 flex flex-wrap items-center gap-5">
        <div role="img" aria-label={'Gráfico de pastel: ' + base.headers[columnIndex]} className="size-44 shrink-0 rounded-full border-[14px] border-white shadow-[0_0_0_1px_#ecdee1]" style={{ background: pieGradient }} />
        <ul className="max-h-96 min-w-[220px] flex-1 divide-y divide-line overflow-y-auto pr-2">
          {visibleCategories.map(([label, count], index) => <li key={label} className="flex items-center justify-between gap-3 py-2"><span className="flex min-w-0 items-center gap-2"><span className="size-3 shrink-0 rounded-sm" style={{ background: chartColors[index % chartColors.length] }} /><span className="break-words">{label}</span></span><span className="shrink-0 font-semibold tabular-nums">{number.format(count)} ({Math.round(count * 100 / columnValues.length)}%)</span></li>)}
        </ul>
      </div> : <ul className="mt-4 grid max-h-96 gap-2 overflow-y-auto pr-2">
        {visibleCategories.map(([label, count], index) => <li key={label} className="grid grid-cols-[minmax(90px,30%)_minmax(0,1fr)_auto] items-center gap-2"><span className="break-words text-sm">{label}</span><div className="h-5 overflow-hidden rounded bg-rosewash"><div className="h-full rounded" style={{ width: Math.max(2, count * 100 / (visibleCategories[0]?.[1] ?? 1)) + '%', background: chartColors[index % chartColors.length] }} /></div><span className="min-w-12 text-right text-sm font-semibold tabular-nums">{number.format(count)}</span></li>)}
      </ul>}
    </section>
    {base.qcSchema && <div className="mt-5 grid gap-5 xl:grid-cols-[.93fr_1.27fr]">
      <section className={`${panel} min-w-0 p-4 lg:p-[18px]`}>
        <h2 className="text-lg font-semibold tracking-tight">Estado de los QC</h2>
        <p className="mt-1 text-muted">Distribución de los {number.format(records.length)} registros</p>
        <div className="mt-4 flex flex-wrap items-center justify-center gap-4 sm:justify-start">
          <div className="relative grid w-[clamp(130px,11.6vw,174px)] shrink-0 place-items-center">
            <svg aria-hidden="true" viewBox="0 0 120 120" className="w-full -rotate-0">
              <circle cx="60" cy="60" r="49" fill="none" stroke="#f5e7ea" strokeWidth="17" />
              {counts.map((value, i) => {
                const size = records.length ? value * 100 / records.length : 0
                const offset = progress
                progress += size
                const gap = counts.filter(Boolean).length > 1 ? Math.min(.85, size * .25) : 0
                return size > 0 && <circle key={i} cx="60" cy="60" r="49" fill="none" stroke={tones[i]} strokeWidth="17" pathLength="100" strokeDasharray={`${size - gap} ${100 - size + gap}`} strokeDashoffset={-offset} />
              })}
            </svg>
            <div className="absolute text-center"><p className="text-[clamp(24px,2.1vw,31px)] leading-none font-bold tabular-nums">{number.format(records.length)}</p><p className="mt-1 text-muted">QC en total</p></div>
          </div>
          <ul className="min-w-[182px] flex-1 divide-y divide-line">
            {counts.map((count, i) => <li key={statuses[i]} className="grid grid-cols-[1fr_auto_40px] items-center gap-2 py-2.5">
              <span className="flex items-center gap-2 font-medium"><span className="size-2.5 shrink-0 rounded-full" style={{ background: tones[i] }} />{statuses[i]}s</span>
              <span className="font-semibold tabular-nums">{number.format(count)}</span><span className="text-right text-muted">{percent(count)} %</span>
            </li>)}
          </ul>
        </div>
      </section>
      <section className={`${panel} min-w-0 p-4 lg:p-[18px]`}>
        <div className="flex flex-wrap items-start justify-between gap-2">
          <div><h2 className="text-lg font-semibold tracking-tight">Errores por {group === 'company' ? 'empresa' : 'cuadrilla'}</h2><p className="mt-1 text-muted">Recuento de errores registrados</p></div>
          <div role="group" aria-label="Agrupar errores" className="flex rounded-lg border border-line bg-canvas p-0.5">
            {([['company', 'Empresa'], ['crew', 'Cuadrilla']] as const).map(([key, label]) => <button key={key} type="button" aria-pressed={group === key} onClick={() => setGroup(key)} className={`min-h-11 rounded-md px-3 text-sm font-semibold ${group === key ? 'bg-rosebadge text-accent' : 'text-muted hover:bg-white'}`}>{label}</button>)}
          </div>
        </div>
        {bars.length ? <div className="mt-3 grid grid-cols-[minmax(72px,26%)_minmax(0,1fr)]">
          <ul className="col-span-2 grid max-h-[170px] grid-cols-subgrid overflow-y-auto" aria-label="Errores registrados">
            {bars.map(([label, value], i) => <li key={label} className="col-span-2 grid min-h-9 grid-cols-subgrid items-center gap-x-1.5">
              <span className="break-words py-1 pr-1 font-medium">{label}</span>
              <div className="relative flex h-full items-center pr-8">
                <div aria-hidden="true" className="pointer-events-none absolute inset-y-0 left-0 right-8 flex justify-between">{[0, 1, 2, 3].map(tick => <span key={tick} className="border-l border-line" />)}</div>
                <div className="relative flex h-4 items-center rounded-[4px]" style={{ width: `${value * 100 / scale}%`, background: tones[i === 0 ? 0 : 1] }}><span className="absolute left-full pl-2 font-semibold tabular-nums">{number.format(value)}</span></div>
              </div>
            </li>)}
          </ul>
          <div className="col-start-2 mt-1.5 flex justify-between pr-7 text-xs text-muted">{[0, 1, 2, 3].map(tick => <span key={tick}>{number.format(tick * scale / 3)}</span>)}</div>
        </div> : <p className="mt-6 rounded-lg bg-canvas p-3 text-muted">No hay registros para estos filtros.</p>}
      </section>
    </div>}
    {base.qcSchema && <section className={`${panel} mt-5 min-w-0 overflow-hidden`}>
      <div className="flex flex-wrap items-start justify-between gap-2 px-4 pt-3.5 pb-3 lg:px-[18px]">
        <div><h2 className="text-lg font-semibold tracking-tight">Pendientes de cierre en ISDP</h2><p className="mt-1 text-muted">Reportes que todavía requieren cierre en ISDP.</p></div>
        <Badge>{number.format(pending.length)} pendientes</Badge>
      </div>
      <div className="overflow-x-auto" tabIndex={0} role="region" aria-label="Tabla de pendientes de cierre">
        <table className="w-full min-w-[670px] text-left">
          <thead className="bg-canvas text-muted"><tr>{columnLabels.map(label => <th scope="col" key={label} className="px-3 py-2 font-semibold first:pl-4">{label}</th>)}</tr></thead>
          <tbody className="divide-y divide-line">
            {(expanded ? pending : pending.slice(0, 3)).map(row => <tr key={row.id}><th scope="row" className="px-3 py-2 pl-4 font-semibold">{row.id}</th><td className="px-3 py-2">{row.company}</td><td className="px-3 py-2">{row.crew}</td><td className="px-3 py-2">{row.work}</td><td className="px-3 py-2"><Badge>{row.status}</Badge></td><td className="px-3 py-2 font-medium text-accent">{row.closure}</td></tr>)}
            {!pending.length && <tr><td colSpan={6} className="p-4 text-muted">No hay pendientes de cierre para estos filtros.</td></tr>}
          </tbody>
        </table>
      </div>
      {pending.length > 0 && <div className="flex flex-wrap items-center justify-between gap-x-3 border-t border-line px-4 text-muted">
        <p className="py-2">Mostrando {expanded ? pending.length : Math.min(3, pending.length)} de {pending.length} reportes{base.example ? ' de ejemplo' : ''}</p>
        {pending.length > 3 && <button className="min-h-11 rounded-lg px-2 font-semibold text-accent hover:bg-rosewash" aria-expanded={expanded} onClick={() => setExpanded(!expanded)}>{expanded ? 'Mostrar menos' : 'Ver todos'}</button>}
      </div>}
    </section>}
    <section className={panel + " mt-5 min-w-0 overflow-hidden"}>
      <div className="flex flex-wrap items-start justify-between gap-2 px-4 pt-3.5 pb-3 lg:px-[18px]">
        <div><h2 className="text-lg font-semibold tracking-tight">Todos los registros de QC</h2><p className="mt-1 text-muted">Datos del archivo importado según los filtros seleccionados.</p></div>
        <Badge>{number.format(records.length)} registros</Badge>
      </div>
      <div className="overflow-x-auto" tabIndex={0} role="region" aria-label="Todos los registros de QC">
        <table className="w-full min-w-[940px] text-left">
          <thead className="bg-canvas text-muted"><tr>{base.headers.map((label, index) => <th scope="col" key={index + '-' + label} className="px-3 py-2 font-semibold first:pl-4">{label}</th>)}</tr></thead>
          <tbody className="divide-y divide-line">
            {(recordsExpanded ? records : records.slice(0, 10)).map(row => <tr key={row.id}>
              {base.headers.map((_, index) => <td key={index} className="px-3 py-2">{row.raw[index] || '—'}</td>)}
            </tr>)}
            {!records.length && <tr><td colSpan={Math.max(base.headers.length, 1)} className="p-4 text-muted">No hay registros para estos filtros.</td></tr>}
          </tbody>
        </table>
      </div>
      {records.length > 0 && <div className="flex flex-wrap items-center justify-between gap-x-3 border-t border-line px-4 text-muted">
        <p className="py-2">Mostrando {recordsExpanded ? records.length : Math.min(10, records.length)} de {number.format(records.length)} registros</p>
        {records.length > 10 && <button className="min-h-11 rounded-lg px-2 font-semibold text-accent hover:bg-rosewash" aria-expanded={recordsExpanded} onClick={() => setRecordsExpanded(!recordsExpanded)}>{recordsExpanded ? 'Mostrar menos' : 'Ver todos'}</button>}
      </div>}
    </section>
  </>
}

const readPage = (): Page => window.location.hash === '#visualizar-datos' ? 'dashboard' : 'upload'

export default function App() {
  const [page, setPage] = useState<Page>(readPage)
  const [base, setBase] = useState(makeExample)
  const main = useRef<HTMLElement>(null)
  useEffect(() => {
    const onHashChange = () => {
      setPage(readPage())
      window.scrollTo(0, 0)
      requestAnimationFrame(() => main.current?.focus({ preventScroll: true }))
    }
    window.addEventListener('hashchange', onHashChange)
    return () => window.removeEventListener('hashchange', onHashChange)
  }, [])
  return <div className="min-h-screen md:grid md:grid-cols-[180px_minmax(0,1fr)] xl:grid-cols-[clamp(205px,16vw,250px)_minmax(0,1fr)]">
    <aside className="flex flex-col border-b border-line bg-white px-4 py-3 md:sticky md:top-0 md:h-screen md:border-r md:border-b-0 md:px-4 md:py-6 xl:px-5">
      <a aria-label="dato Local, Cargar Excel" href="#cargar-excel" className="flex min-h-11 w-fit items-center gap-2.5 rounded-lg">
        <span className="grid size-[34px] place-items-center rounded-[9px] bg-accent text-white"><Icon name="logo" size={22} /></span>
        <span className="flex items-center gap-1.5"><span className="text-[27px] leading-none font-bold tracking-[-.055em]">dato</span><span className="text-xs font-bold text-accent">LOCAL</span></span>
      </a>
      <p className="mt-12 mb-3 hidden pl-1 text-xs font-semibold tracking-wide text-muted md:block">ESPACIO DE TRABAJO</p>
      <nav aria-label="Espacio de trabajo" className="mt-2 flex flex-wrap gap-1 md:mt-0 md:flex-col md:gap-2">
        {nav.map(item => <a key={item.page} href={item.href} aria-current={page === item.page ? 'page' : undefined} className={`flex min-h-11 items-center gap-2.5 rounded-lg px-3 font-semibold ${page === item.page ? 'bg-rosebadge text-accent' : 'text-muted hover:bg-canvas'}`}><Icon name={item.icon} size={18} />{item.label}</a>)}
      </nav>
      <div className="mt-auto hidden rounded-[11px] bg-rosewash p-3.5 md:block">
        <p className="flex items-center gap-2 font-semibold"><span className="size-[7px] shrink-0 rounded-full bg-accent" />Procesamiento local</p>
        <p className="mt-2 leading-snug text-muted">Tus datos se quedan en tu computadora.</p>
      </div>
    </aside>
    <div className="min-w-0">
      <header className="flex min-h-[60px] flex-wrap items-center justify-between gap-x-3 gap-y-1 border-b border-line bg-white px-4 py-3 text-muted sm:px-6 md:min-h-[74px] lg:px-9 xl:px-11">
        <div className="flex flex-wrap items-center gap-x-3"><span>Control de calidad</span><span aria-hidden="true">/</span><span className="font-semibold text-ink">{nav.find(item => item.page === page)?.label}</span></div>
        <div className="flex items-center gap-2"><span className="size-[7px] shrink-0 rounded-full bg-accent" />Sesión local</div>
      </header>
      <main tabIndex={-1} ref={main} className="mx-auto max-w-[1600px] px-4 pt-7 pb-9 outline-none sm:px-6 lg:px-9 lg:pt-9 xl:px-11">
        {page === 'upload' ? <Upload base={base} onImport={setBase} /> : <Dashboard base={base} />}
      </main>
    </div>
  </div>
}
