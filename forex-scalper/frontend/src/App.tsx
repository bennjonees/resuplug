import { useEffect, useMemo, useRef, useState } from 'react'
import axios from 'axios'
import { createChart, ColorType, LineStyle, CandlestickSeries, LineSeries } from 'lightweight-charts'
import type { UTCTimestamp } from 'lightweight-charts'
import { Settings, Play, BarChart3, Activity } from 'lucide-react'
import './index.css'

const API_BASE = 'http://localhost:8001'

type Candle = { t: string; o: number; h: number; l: number; c: number }

type IndicatorPoint = Candle & {
  rsi: number
  ema_fast: number
  ema_slow: number
  macd: number
  macd_signal: number
  bb_high: number
  bb_low: number
}

function useIndicators(symbol: string, timeframe: string) {
  const [data, setData] = useState<IndicatorPoint[]>([])
  const [loading, setLoading] = useState(false)
  const [error, setError] = useState<string | null>(null)

  useEffect(() => {
    let isActive = true
    const fetchData = async () => {
      setLoading(true)
      setError(null)
      try {
        const res = await axios.get(`${API_BASE}/indicators`, { params: { symbol, timeframe } })
        if (!isActive) return
        setData(res.data.data)
      } catch (e: any) {
        setError(e?.message ?? 'Failed to load indicators')
      } finally {
        setLoading(false)
      }
    }
    fetchData()
    const id = setInterval(fetchData, 15_000)
    return () => { isActive = false; clearInterval(id) }
  }, [symbol, timeframe])

  return { data, loading, error }
}

function numberFmt(v: number | undefined, digits = 5) {
  if (v == null) return '-'
  return v.toFixed(digits)
}

function Header({ symbol, setSymbol, timeframe, setTimeframe }: any) {
  return (
    <div className="flex items-center justify-between px-6 py-4 border-b border-white/10" style={{ backgroundColor: '#121826' }}>
      <div className="flex items-center gap-3">
        <Activity color="#00d1ff" />
        <div className="text-xl font-semibold tracking-wide">AstraFX Scalper</div>
        <span className="text-white/40">v0.1</span>
      </div>
      <div className="flex items-center gap-3">
        <input value={symbol} onChange={e => setSymbol(e.target.value)} className="bg-black/60 border border-white/10 rounded px-3 py-2 focus:outline-none" placeholder="e.g. EURUSD=X" />
        <select value={timeframe} onChange={e => setTimeframe(e.target.value)} className="bg-black/60 border border-white/10 rounded px-3 py-2">
          {['1m','5m','15m','30m','1h','4h','1d'].map(tf => <option key={tf} value={tf}>{tf}</option>)}
        </select>
        <button className="inline-flex items-center gap-2 text-cyan-300 border border-cyan-500/40 rounded px-3 py-2 hover:bg-cyan-500/10">
          <Play size={16}/> Live
        </button>
        <button className="inline-flex items-center gap-2 text-white border border-white/10 rounded px-3 py-2 hover:bg-white/10">
          <Settings size={16}/> Settings
        </button>
      </div>
    </div>
  )
}

function ChartPanel({ data }: { data: IndicatorPoint[] }) {
  const containerRef = useRef<HTMLDivElement | null>(null)
  const chartRef = useRef<any>(null)
  const candleSeriesRef = useRef<any>(null)
  const emaFastSeriesRef = useRef<any>(null)
  const emaSlowSeriesRef = useRef<any>(null)
  const bbHighSeriesRef = useRef<any>(null)
  const bbLowSeriesRef = useRef<any>(null)

  const candles = useMemo(() => data.map(d => ({ time: (Date.parse(d.t)/1000) as UTCTimestamp, open: d.o, high: d.h, low: d.l, close: d.c })), [data])
  const emaFast = useMemo(() => data.map(d => ({ time: (Date.parse(d.t)/1000) as UTCTimestamp, value: d.ema_fast })), [data])
  const emaSlow = useMemo(() => data.map(d => ({ time: (Date.parse(d.t)/1000) as UTCTimestamp, value: d.ema_slow })), [data])
  const bbHigh = useMemo(() => data.map(d => ({ time: (Date.parse(d.t)/1000) as UTCTimestamp, value: d.bb_high })), [data])
  const bbLow = useMemo(() => data.map(d => ({ time: (Date.parse(d.t)/1000) as UTCTimestamp, value: d.bb_low })), [data])

  useEffect(() => {
    if (!containerRef.current) return
    if (chartRef.current) return
    const chart = createChart(containerRef.current, {
      autoSize: true,
      layout: { background: { type: ColorType.Solid, color: '#0b0f17' }, textColor: '#a7b0c0' },
      grid: { vertLines: { color: '#182235' }, horzLines: { color: '#182235' } },
      rightPriceScale: { borderColor: '#2a3550' },
      timeScale: { borderColor: '#2a3550' },
      crosshair: { mode: 1 },
    })
    candleSeriesRef.current = chart.addSeries(CandlestickSeries, { upColor: '#19e38a', downColor: '#ff3b6b', borderVisible: false, wickUpColor: '#19e38a', wickDownColor: '#ff3b6b' })
    emaFastSeriesRef.current = chart.addSeries(LineSeries, { color: '#00d1ff', lineWidth: 2 })
    emaSlowSeriesRef.current = chart.addSeries(LineSeries, { color: '#7f59ff', lineWidth: 2, lineStyle: LineStyle.Dotted })
    bbHighSeriesRef.current = chart.addSeries(LineSeries, { color: 'rgba(255,255,255,0.25)' })
    bbLowSeriesRef.current = chart.addSeries(LineSeries, { color: 'rgba(255,255,255,0.25)' })

    candleSeriesRef.current.setData(candles)
    emaFastSeriesRef.current.setData(emaFast)
    emaSlowSeriesRef.current.setData(emaSlow)
    bbHighSeriesRef.current.setData(bbHigh)
    bbLowSeriesRef.current.setData(bbLow)

    chart.timeScale().fitContent()

    chartRef.current = chart
    return () => chart.remove()
  }, [])

  useEffect(() => {
    if (!chartRef.current) return
    candleSeriesRef.current?.setData(candles)
    emaFastSeriesRef.current?.setData(emaFast)
    emaSlowSeriesRef.current?.setData(emaSlow)
    bbHighSeriesRef.current?.setData(bbHigh)
    bbLowSeriesRef.current?.setData(bbLow)
  }, [candles, emaFast, emaSlow, bbHigh, bbLow])

  const last = data.at(-1)

  return (
    <div className="h-[520px] rounded-lg border border-white/10 overflow-hidden" style={{ backgroundColor: '#121826' }}>
      <div className="flex items-center justify-between p-3 border-b border-white/10">
        <div className="flex items-center gap-2 text-white/70">
          <BarChart3 color="#00d1ff"/>
          <span>Price • RSI • EMAs • Bollinger Bands</span>
        </div>
        <div className="text-sm text-white/60">
          O {numberFmt(last?.o)} H {numberFmt(last?.h)} L {numberFmt(last?.l)} C {numberFmt(last?.c)}
        </div>
      </div>
      <div ref={containerRef} className="h-[470px]"/>
    </div>
  )
}

function StatsPanel({ data, loading }: { data: IndicatorPoint[]; loading: boolean }) {
  const last = data.at(-1)
  return (
    <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
      <div className="rounded border border-white/10 p-4" style={{ backgroundColor: '#121826' }}>
        <div className="text-white/50 text-xs">RSI</div>
        <div className="text-2xl font-semibold" style={{ color: '#00d1ff' }}>{numberFmt(last?.rsi, 2)}</div>
      </div>
      <div className="rounded border border-white/10 p-4" style={{ backgroundColor: '#121826' }}>
        <div className="text-white/50 text-xs">EMA Fast</div>
        <div className="text-2xl font-semibold">{numberFmt(last?.ema_fast, 5)}</div>
      </div>
      <div className="rounded border border-white/10 p-4" style={{ backgroundColor: '#121826' }}>
        <div className="text-white/50 text-xs">EMA Slow</div>
        <div className="text-2xl font-semibold">{numberFmt(last?.ema_slow, 5)}</div>
      </div>
      <div className="rounded border border-white/10 p-4" style={{ backgroundColor: '#121826' }}>
        <div className="text-white/50 text-xs">MACD</div>
        <div className="text-2xl font-semibold">{numberFmt(last?.macd, 5)}</div>
      </div>
      {loading && <div className="col-span-full text-white/50 text-sm">Loading…</div>}
    </div>
  )
}

export default function App() {
  const [symbol, setSymbol] = useState('EURUSD=X')
  const [timeframe, setTimeframe] = useState('15m')
  const { data, loading, error } = useIndicators(symbol, timeframe)

  return (
    <div className="min-h-screen">
      <Header symbol={symbol} setSymbol={setSymbol} timeframe={timeframe} setTimeframe={setTimeframe} />
      <main className="px-6 py-6 space-y-6">
        {error && <div className="text-red-400 text-sm">{error}</div>}
        <StatsPanel data={data} loading={loading} />
        <ChartPanel data={data} />
      </main>
    </div>
  )
}
