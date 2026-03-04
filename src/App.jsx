import { useState, useEffect, useRef } from 'react'
import * as XLSX from 'xlsx'

// ─── Default data ────────────────────────────────────────────────────────────
const DEFAULT_LETTERS = [{ text: 'ب' }, { text: 'س' }, { text: 'ع' }]
const DEFAULT_MOTS = [{ text: 'كِتَاب' }, { text: 'مَدْرَسَة' }, { text: 'قَلَم' }]
const DEFAULT_PSEUDO = [{ text: 'بَرْتَش' }, { text: 'كَلْمَف' }, { text: 'دُوطَع' }]

const PHASE_META = {
  lettres:    { label: 'حروف — Lettres',            icon: 'أ' },
  mots:       { label: 'كلمات — Mots',               icon: '📖' },
  pseudoMots: { label: 'كلمات مزيفة — Pseudo-mots',  icon: '🔀' },
}
const PHASE_ORDER = ['lettres', 'mots', 'pseudoMots']

// ─── Excel parsing ───────────────────────────────────────────────────────────
function parseExcelFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' })
        const sheet = wb.Sheets[wb.SheetNames[0]]
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' })
        if (rows.length < 2) { resolve(null); return }
        const headers = rows[0].map((h) => String(h || '').trim().toLowerCase())
        const findCol = (patterns) => headers.findIndex((h) => patterns.some((p) => p.test(h)))
        const colL = findCol([/^lettres?$/i, /^حروف$/i, /^letters?$/i])
        const colM = findCol([/^mots?$/i, /^كلمات?$/i, /^words?$/i])
        const colP = findCol([/^pseudo/i, /^كلمات.*مزيف/i])
        const extract = (col) => col < 0 ? [] : rows.slice(1).map((r) => String(r[col] || '').trim()).filter(Boolean).map((t) => ({ text: t }))
        resolve({ lettres: extract(colL), mots: extract(colM), pseudoMots: extract(colP) })
      } catch (err) { reject(err) }
    }
    reader.onerror = () => reject(new Error('File read error'))
    reader.readAsArrayBuffer(file)
  })
}

function downloadSampleExcel() {
  const rows = [
    ['lettres', 'mots', 'pseudo-mots'],
    ['ب', 'كِتَاب', 'بَرْتَش'],
    ['ت', 'مَدْرَسَة', 'كَلْمَف'],
    ['ث', 'قَلَم', 'دُوطَع'],
  ]
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'data')
  XLSX.writeFile(wb, 'samar_sample.xlsx')
}

// ─── Helpers ─────────────────────────────────────────────────────────────────
function fmt(ms) {
  const s = Math.floor(ms / 1000)
  return `${String(Math.floor(s / 60)).padStart(2, '0')}:${String(s % 60).padStart(2, '0')}`
}
function fmtMs(ms) {
  if (ms == null) return '—'
  return (ms / 1000).toFixed(2) + ' s'
}

// ─── Export results to Excel ─────────────────────────────────────────────────
function exportResults(allResults, sessionMs, title, subtitle) {
  const wb = XLSX.utils.book_new()
  for (const phase of PHASE_ORDER) {
    const res = allResults[phase] || []
    const responded = res.filter((r) => r.reactionMs != null)
    const avg = responded.length ? responded.reduce((a, r) => a + r.reactionMs, 0) / responded.length : 0
    const rows = [
      ['item', 'reaction_time_ms', 'reaction_time_s', 'status'],
      ...res.map((r) => [r.text, r.reactionMs ?? '', r.reactionMs != null ? (r.reactionMs / 1000).toFixed(2) : '', r.reactionMs != null ? 'responded' : 'timeout']),
      [], ['Items', res.length], ['Responded', responded.length],
      ['Avg reaction (s)', responded.length ? (avg / 1000).toFixed(2) : '—'],
      ['Fastest (s)', responded.length ? (Math.min(...responded.map((r) => r.reactionMs)) / 1000).toFixed(2) : '—'],
    ]
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), PHASE_META[phase].label.split('—')[0].trim())
  }
  const summary = [
    ['Phase', 'Items', 'Responded', 'Avg (s)', 'Fastest (s)'],
    ...PHASE_ORDER.map((p) => {
      const res = allResults[p] || []
      const ok = res.filter((r) => r.reactionMs != null)
      const avg = ok.length ? ok.reduce((a, r) => a + r.reactionMs, 0) / ok.length : 0
      return [PHASE_META[p].label, res.length, ok.length, ok.length ? (avg / 1000).toFixed(2) : '—', ok.length ? (Math.min(...ok.map((r) => r.reactionMs)) / 1000).toFixed(2) : '—']
    }),
    [],
    ['Session time', fmt(sessionMs)],
    [], ['Title', title || ''], ['Subtitle', subtitle || ''],
  ]
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(summary), 'Résumé')
  XLSX.writeFile(wb, `samar_results_${new Date().toISOString().slice(0, 19).replace(/[:T]/g, '-')}.xlsx`)
}

// ═════════════════════════════════════════════════════════════════════════════
export default function App() {
  const [screen, setScreen] = useState('home')
  const [data, setData] = useState({ lettres: DEFAULT_LETTERS, mots: DEFAULT_MOTS, pseudoMots: DEFAULT_PSEUDO })
  const [importError, setImportError] = useState(null)
  const [isCustom, setIsCustom] = useState(false)
  const [testTitle, setTestTitle] = useState('إِقْرَأْ أَسْمَاءُ هَذِهِ الْحُرُوف')
  const [testSubtitle, setTestSubtitle] = useState('Test de lecture — Lettres, Mots, Pseudo-mots')

  // Test state — rendered values
  const [phase, setPhase] = useState('lettres')
  const [idx, setIdx] = useState(0)
  const [allResults, setAllResults] = useState({ lettres: [], mots: [], pseudoMots: [] })
  const [recordings, setRecordings] = useState([])
  const [feedback, setFeedback] = useState(null)
  const [reactionDisplay, setReactionDisplay] = useState(null)
  const [isRec, setIsRec] = useState(false)
  const [elapsed, setElapsed] = useState('00:00')
  const [sessionMs, setSessionMs] = useState(0)

  // All mutable state in refs to avoid stale closures
  const r = useRef({
    phase: 'lettres', idx: 0, data: null,
    stream: null, recorder: null, chunks: [],
    audioCtx: null, analyser: null, source: null, rafId: null,
    itemStart: 0, voiceOnset: null, detected: false,
    warmupDone: false, baselineRms: 0, warmupSamples: [],
    autoTimer: null, sessionStart: 0, clockTimer: null,
    allResults: { lettres: [], mots: [], pseudoMots: [] },
    recordings: [],
  })

  // ─── Voice detection via RMS of time-domain data ────────────────────────────
  // Uses a warmup period to measure ambient noise, then detects when
  // the RMS level exceeds baseline + threshold.
  const startVoiceDetection = () => {
    const ref = r.current
    ref.detected = false
    ref.voiceOnset = null
    ref.warmupDone = false
    ref.baselineRms = 0
    ref.warmupSamples = []
    if (!ref.analyser) return

    const analyser = ref.analyser
    const buf = new Float32Array(analyser.fftSize)
    const WARMUP_MS = 400
    const VOICE_THRESHOLD = 0.02 // RMS above baseline to count as voice
    const warmupStart = Date.now()

    function getRms() {
      analyser.getFloatTimeDomainData(buf)
      let sum = 0
      for (let i = 0; i < buf.length; i++) sum += buf[i] * buf[i]
      return Math.sqrt(sum / buf.length)
    }

    function loop() {
      const rms = getRms()
      const elapsed = Date.now() - warmupStart

      if (!ref.warmupDone) {
        // Collect baseline noise level during warmup
        ref.warmupSamples.push(rms)
        if (elapsed >= WARMUP_MS) {
          ref.warmupDone = true
          ref.baselineRms = ref.warmupSamples.reduce((a, b) => a + b, 0) / ref.warmupSamples.length
        }
      } else if (!ref.detected) {
        // After warmup: detect voice when RMS significantly exceeds baseline
        if (rms > ref.baselineRms + VOICE_THRESHOLD) {
          ref.detected = true
          ref.voiceOnset = Date.now()
          const ms = ref.voiceOnset - ref.itemStart
          setReactionDisplay(ms)
        }
      }

      ref.rafId = requestAnimationFrame(loop)
    }
    loop()
  }

  const stopVoiceDetection = () => {
    if (r.current.rafId) {
      cancelAnimationFrame(r.current.rafId)
      r.current.rafId = null
    }
  }

  // ─── Start recording one item ──────────────────────────────────────────────
  const startItem = () => {
    const ref = r.current
    ref.voiceOnset = null
    ref.detected = false
    ref.warmupDone = false
    ref.warmupSamples = []
    ref.chunks = []
    setFeedback(null)
    setReactionDisplay(null)
    setIsRec(false)

    // Small delay so the item renders on screen before we start timing
    setTimeout(() => {
      ref.itemStart = Date.now()

      // Start MediaRecorder for this item
      if (ref.stream) {
        try {
          const rec = new MediaRecorder(ref.stream, { mimeType: 'audio/webm' })
          rec.ondataavailable = (e) => { if (e.data.size > 0) ref.chunks.push(e.data) }
          rec.start()
          ref.recorder = rec
          setIsRec(true)
        } catch {
          setIsRec(false)
        }
      }

      // Start voice detection (includes warmup period)
      startVoiceDetection()

      // Auto-advance after 5 seconds
      if (ref.autoTimer) clearTimeout(ref.autoTimer)
      ref.autoTimer = setTimeout(() => finishItem(), 5000)
    }, 150)
  }

  // ─── Finish recording one item ─────────────────────────────────────────────
  const finishItem = () => {
    const ref = r.current
    if (ref.autoTimer) { clearTimeout(ref.autoTimer); ref.autoTimer = null }
    stopVoiceDetection()

    const reactionMs = ref.voiceOnset ? ref.voiceOnset - ref.itemStart : null
    const currentPhase = ref.phase
    const currentIdx = ref.idx
    const list = ref.data[currentPhase] || []
    const itemText = list[currentIdx]?.text || ''

    // Stop recorder and save blob
    if (ref.recorder && ref.recorder.state !== 'inactive') {
      const recorder = ref.recorder
      recorder.onstop = () => {
        const blob = new Blob(ref.chunks, { type: 'audio/webm' })
        const url = URL.createObjectURL(blob)
        ref.recordings.push({ phase: currentPhase, index: currentIdx, url, blob })
        setRecordings([...ref.recordings])
      }
      recorder.stop()
    }
    ref.recorder = null
    setIsRec(false)

    // Save result
    ref.allResults[currentPhase].push({ text: itemText, reactionMs })
    setAllResults({ ...ref.allResults })
    setFeedback(reactionMs != null ? 'done' : 'timeout')
    setReactionDisplay(reactionMs)
  }

  // ─── Advance to next item or next phase ────────────────────────────────────
  const advance = () => {
    const ref = r.current
    const list = ref.data[ref.phase] || []
    const nextIdx = ref.idx + 1

    if (nextIdx < list.length) {
      ref.idx = nextIdx
      setIdx(nextIdx)
      startItem()
    } else {
      // Next phase
      const pi = PHASE_ORDER.indexOf(ref.phase)
      let found = false
      for (let i = pi + 1; i < PHASE_ORDER.length; i++) {
        const np = PHASE_ORDER[i]
        if (ref.data[np]?.length > 0) {
          ref.phase = np
          ref.idx = 0
          setPhase(np)
          setIdx(0)
          startItem()
          found = true
          break
        }
      }
      if (!found) endSession()
    }
  }

  // ─── Handle "Next" button ──────────────────────────────────────────────────
  const handleNext = () => {
    if (feedback) {
      advance()
    } else {
      finishItem()
    }
  }

  // ─── Start session ─────────────────────────────────────────────────────────
  const startSession = async () => {
    const ref = r.current

    // Get mic
    try {
      ref.stream = await navigator.mediaDevices.getUserMedia({ audio: true })
    } catch {
      ref.stream = null
    }

    // Create a single AudioContext + analyser for the whole session
    if (ref.stream) {
      try {
        const ctx = new (window.AudioContext || window.webkitAudioContext)()
        const source = ctx.createMediaStreamSource(ref.stream)
        const analyser = ctx.createAnalyser()
        analyser.fftSize = 512
        analyser.smoothingTimeConstant = 0.3
        source.connect(analyser)
        ref.audioCtx = ctx
        ref.analyser = analyser
        ref.source = source
      } catch {
        ref.audioCtx = null
        ref.analyser = null
      }
    }

    // Reset state
    ref.allResults = { lettres: [], mots: [], pseudoMots: [] }
    ref.recordings = []
    ref.data = data
    ref.phase = 'lettres'
    ref.idx = 0

    // Skip empty phases at the start
    for (const p of PHASE_ORDER) {
      if (data[p]?.length > 0) {
        ref.phase = p
        break
      }
    }

    ref.sessionStart = Date.now()

    setAllResults({ lettres: [], mots: [], pseudoMots: [] })
    setRecordings([])
    setPhase(ref.phase)
    setIdx(0)
    setFeedback(null)
    setReactionDisplay(null)
    setSessionMs(0)
    setElapsed('00:00')
    setScreen('test')

    // Session clock
    ref.clockTimer = setInterval(() => {
      const ms = Date.now() - ref.sessionStart
      setSessionMs(ms)
      setElapsed(fmt(ms))
    }, 250)

    // Small delay to let React render the test screen before starting recording
    setTimeout(() => startItem(), 200)
  }

  // ─── End session ───────────────────────────────────────────────────────────
  const endSession = () => {
    const ref = r.current
    if (ref.clockTimer) { clearInterval(ref.clockTimer); ref.clockTimer = null }
    if (ref.autoTimer) { clearTimeout(ref.autoTimer); ref.autoTimer = null }
    stopVoiceDetection()
    if (ref.recorder && ref.recorder.state !== 'inactive') ref.recorder.stop()
    if (ref.source) { try { ref.source.disconnect() } catch {} }
    if (ref.audioCtx) { try { ref.audioCtx.close() } catch {} }
    if (ref.stream) ref.stream.getTracks().forEach((t) => t.stop())
    ref.stream = null; ref.audioCtx = null; ref.analyser = null; ref.source = null; ref.recorder = null

    setSessionMs(Date.now() - ref.sessionStart)
    setIsRec(false)
    setScreen('results')
  }

  const handleStopSession = () => {
    if (r.current.recorder && r.current.recorder.state !== 'inactive') {
      finishItem()
    }
    setTimeout(() => endSession(), 100)
  }

  // ─── Import ────────────────────────────────────────────────────────────────
  const handleImport = async (e) => {
    const file = e.target.files?.[0]
    if (!file) return
    setImportError(null)
    try {
      const parsed = await parseExcelFile(file)
      if (!parsed || (!parsed.lettres.length && !parsed.mots.length && !parsed.pseudoMots.length)) {
        setImportError("Aucune donnée. Colonnes: 'lettres', 'mots', 'pseudo-mots'.")
        return
      }
      const newData = {
        lettres: parsed.lettres.length ? parsed.lettres : [],
        mots: parsed.mots.length ? parsed.mots : [],
        pseudoMots: parsed.pseudoMots.length ? parsed.pseudoMots : [],
      }
      setData(newData)
      setIsCustom(true)
    } catch (err) {
      setImportError(err.message)
    }
    e.target.value = ''
  }

  // Cleanup on unmount
  useEffect(() => {
    return () => {
      const ref = r.current
      if (ref.clockTimer) clearInterval(ref.clockTimer)
      if (ref.autoTimer) clearTimeout(ref.autoTimer)
      stopVoiceDetection()
      if (ref.stream) ref.stream.getTracks().forEach((t) => t.stop())
      if (ref.audioCtx) try { ref.audioCtx.close() } catch {}
    }
  }, [])

  // ═══════════════════════════════════════════════════════════════════════════
  // HOME
  // ═══════════════════════════════════════════════════════════════════════════
  if (screen === 'home') {
    const totalItems = (data.lettres?.length || 0) + (data.mots?.length || 0) + (data.pseudoMots?.length || 0)
    return (
      <div className="min-h-screen flex items-center justify-center p-4">
        <div className="bg-white/90 backdrop-blur rounded-3xl shadow-2xl p-8 max-w-lg w-full">

          {/* Editable title & subtitle */}
          <div className="mb-6">
            <input
              type="text"
              value={testTitle}
              onChange={(e) => setTestTitle(e.target.value)}
              dir="rtl"
              placeholder="عنوان الاختبار"
              className="w-full font-arabic text-3xl text-gray-800 text-center bg-transparent border-b-2 border-dashed border-gray-300 focus:border-blue-400 outline-none pb-2 mb-3 placeholder-gray-300 transition"
            />
            <input
              type="text"
              value={testSubtitle}
              onChange={(e) => setTestSubtitle(e.target.value)}
              placeholder="Sous-titre du test"
              className="w-full text-center text-sm text-gray-500 bg-transparent border-b-2 border-dashed border-gray-200 focus:border-blue-300 outline-none pb-1 placeholder-gray-300 transition"
            />
          </div>

          {/* Import */}
          <div className="mb-6 p-4 bg-gray-50 rounded-2xl">
            <p className="text-sm text-gray-600 mb-2 font-semibold">📂 Importer une liste (Excel)</p>
            <p className="text-xs text-gray-400 mb-3">
              Colonnes : <code className="bg-gray-200 px-1 rounded">lettres</code>{' '}
              <code className="bg-gray-200 px-1 rounded">mots</code>{' '}
              <code className="bg-gray-200 px-1 rounded">pseudo-mots</code>
            </p>
            <div className="flex flex-wrap gap-2">
              <label className="px-4 py-2 bg-amber-100 hover:bg-amber-200 text-amber-800 font-semibold rounded-xl cursor-pointer transition text-sm">
                📂 Choisir fichier
                <input type="file" accept=".xlsx,.xls" onChange={handleImport} className="hidden" />
              </label>
              <button onClick={downloadSampleExcel} className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold rounded-xl transition text-sm">
                📥 Exemple
              </button>
              {isCustom && (
                <button onClick={() => { setData({ lettres: DEFAULT_LETTERS, mots: DEFAULT_MOTS, pseudoMots: DEFAULT_PSEUDO }); setIsCustom(false) }} className="px-4 py-2 bg-gray-200 hover:bg-gray-300 text-gray-700 rounded-xl transition text-sm">
                  Réinitialiser
                </button>
              )}
            </div>
            {importError && <p className="mt-2 text-sm text-red-500">{importError}</p>}
            {isCustom && <p className="mt-2 text-sm text-green-600">✓ Liste chargée</p>}
          </div>

          {/* Preview */}
          <div className="mb-6 grid grid-cols-3 gap-3">
            {PHASE_ORDER.map((p) => {
              const meta = PHASE_META[p]
              const items = data[p] || []
              return (
                <div key={p} className="bg-gray-50 rounded-xl p-3 text-center">
                  <span className="text-2xl">{meta.icon}</span>
                  <p className="text-xs font-semibold text-gray-700 mt-1">{meta.label.split('—')[0].trim()}</p>
                  <p className="text-xl font-bold text-gray-800">{items.length}</p>
                  {items.length > 0 && (
                    <div className="mt-1 flex flex-wrap gap-1 justify-center">
                      {items.slice(0, 3).map((it, i) => (
                        <span key={i} className="font-arabic text-sm bg-white rounded px-1 shadow-sm">{it.text}</span>
                      ))}
                      {items.length > 3 && <span className="text-xs text-gray-400">+{items.length - 3}</span>}
                    </div>
                  )}
                </div>
              )
            })}
          </div>

          <button
            onClick={startSession}
            disabled={totalItems === 0}
            className="w-full py-4 bg-blue-500 hover:bg-blue-600 disabled:opacity-50 text-white font-bold text-xl rounded-2xl shadow-lg transition"
          >
            ▶ Démarrer le test
          </button>
          <p className="mt-3 text-center text-xs text-gray-400">
            Microphone requis — chaque élément est enregistré individuellement
          </p>
        </div>
      </div>
    )
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // TEST
  // ═══════════════════════════════════════════════════════════════════════════
  if (screen === 'test') {
    const meta = PHASE_META[phase]
    const list = data[phase] || []
    const progress = list.length > 0 ? ((idx + 1) / list.length) * 100 : 0
    const phaseIdx = PHASE_ORDER.indexOf(phase)

    return (
      <div className="min-h-screen flex items-center justify-center p-4">
        <div className="bg-white/90 backdrop-blur rounded-3xl shadow-2xl p-8 max-w-lg w-full">

          {/* Phase dots + label + clock */}
          <div className="flex items-center justify-between mb-4">
            <div className="flex gap-2">
              {PHASE_ORDER.map((p, i) => (
                <div key={p} className={`w-3 h-3 rounded-full transition-all ${i < phaseIdx ? 'bg-green-400' : i === phaseIdx ? 'bg-blue-500 scale-125' : 'bg-gray-300'}`} />
              ))}
            </div>
            <span className="text-sm font-semibold text-gray-600">{meta.icon} {meta.label}</span>
            <span className="text-sm tabular-nums font-bold text-gray-500">{elapsed}</span>
          </div>

          {/* Progress */}
          <div className="w-full h-2 bg-gray-200 rounded-full mb-4 overflow-hidden">
            <div className="h-full bg-blue-400 rounded-full transition-all duration-300" style={{ width: `${progress}%` }} />
          </div>
          <p className="text-center text-sm text-gray-500 mb-2">{idx + 1} / {list.length}</p>

          {/* Item card */}
          <div className={`bg-gray-50 rounded-2xl p-8 mb-4 text-center transition-all duration-300 ${feedback === 'done' ? 'ring-4 ring-green-400' : feedback === 'timeout' ? 'ring-4 ring-orange-400' : ''}`}>
            <p className="font-arabic text-lg text-gray-500 mb-2" dir="rtl">
              {phase === 'lettres' ? 'حرف' : phase === 'mots' ? 'كلمة' : 'كلمة مزيفة'}
            </p>
            {list[idx] ? (
              <div key={`${phase}-${idx}`} className="font-arabic text-7xl md:text-8xl text-gray-800 animate-fade-in" dir="rtl">
                {list[idx].text}
              </div>
            ) : (
              <div className="h-24" />
            )}

            {/* Live reaction time */}
            {reactionDisplay != null && !feedback && (
              <p className="mt-3 text-green-600 text-sm animate-slide-up">🗣️ Voix détectée — {fmtMs(reactionDisplay)}</p>
            )}
            {feedback === 'done' && (
              <p className="mt-3 text-green-600 font-semibold animate-slide-up">✅ Réaction : {fmtMs(reactionDisplay)}</p>
            )}
            {feedback === 'timeout' && (
              <p className="mt-3 text-orange-500 font-semibold animate-slide-up">⏱️ Pas de voix détectée</p>
            )}
          </div>

          {/* Mic indicator */}
          {isRec && !feedback && (
            <div className="flex flex-col items-center mb-4">
              <div className="flex gap-1 items-end h-10 justify-center">
                {[0, 1, 2, 3, 4].map((i) => (
                  <div key={i} className="w-2 rounded-full bg-pink-400 animate-wave-bar" style={{ animationDelay: `${i * 0.15}s` }} />
                ))}
              </div>
              <span className="mt-1 text-sm text-pink-600">🎤 Enregistrement...</span>
            </div>
          )}

          {/* Buttons */}
          <div className="flex gap-3 justify-center">
            <button onClick={handleNext} className="flex-1 py-3 bg-green-500 hover:bg-green-600 text-white font-bold rounded-2xl shadow-lg transition text-lg">
              {feedback ? 'التالي ➜' : 'التالي (passer)'}
            </button>
            <button onClick={handleStopSession} className="px-5 py-3 bg-red-400 hover:bg-red-500 text-white font-bold rounded-2xl shadow-lg transition">
              Stop
            </button>
          </div>
          <p className="mt-4 text-center text-xs text-gray-400">5 s max — avance automatiquement</p>
        </div>
      </div>
    )
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // RESULTS
  // ═══════════════════════════════════════════════════════════════════════════
  if (screen === 'results') {
    const stats = PHASE_ORDER.map((p) => {
      const res = allResults[p] || []
      const ok = res.filter((r) => r.reactionMs != null)
      const avg = ok.length ? ok.reduce((a, b) => a + b.reactionMs, 0) / ok.length : 0
      const fastest = ok.length ? Math.min(...ok.map((r) => r.reactionMs)) : 0
      const slowest = ok.length ? Math.max(...ok.map((r) => r.reactionMs)) : 0
      return { phase: p, total: res.length, responded: ok.length, avg, fastest, slowest, results: res }
    })

    return (
      <div className="min-h-screen flex items-center justify-center p-4">
        <div className="bg-white/90 backdrop-blur rounded-3xl shadow-2xl p-8 max-w-3xl w-full">
          <h2 className="font-arabic text-2xl text-gray-800 mb-1 text-center" dir="rtl">{testTitle || 'النتائج'}</h2>
          <p className="text-center text-gray-500 text-sm mb-1">{testSubtitle}</p>
          <p className="text-center text-gray-500 mb-6">Durée totale : {fmt(sessionMs)}</p>

          {/* Summary cards */}
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-6">
            {stats.map(({ phase: p, total, responded, avg, fastest, slowest }) => {
              if (total === 0) return null
              const meta = PHASE_META[p]
              return (
                <div key={p} className="bg-gray-50 rounded-2xl p-4">
                  <h3 className="font-semibold text-gray-700 mb-2 text-center">{meta.icon} {meta.label.split('—')[0].trim()}</h3>
                  <div className="space-y-1 text-sm">
                    <p>Éléments : <strong>{total}</strong></p>
                    <p>Répondu : <strong>{responded}</strong> / {total}</p>
                    <p>Moy. : <strong>{responded ? fmtMs(avg) : '—'}</strong></p>
                    <p>Rapide : <strong>{responded ? fmtMs(fastest) : '—'}</strong></p>
                    <p>Lent : <strong>{responded ? fmtMs(slowest) : '—'}</strong></p>
                  </div>
                </div>
              )
            })}
          </div>

          {/* Detailed tables per phase */}
          {stats.map(({ phase: p, results: res }) => {
            if (!res.length) return null
            const meta = PHASE_META[p]
            return (
              <div key={p} className="mb-6">
                <h3 className="font-semibold text-gray-700 mb-2">{meta.icon} {meta.label}</h3>
                <div className="overflow-x-auto">
                  <table className="w-full text-sm border-collapse">
                    <thead>
                      <tr className="bg-gray-100">
                        <th className="px-3 py-2 text-right font-arabic" dir="rtl">العنصر</th>
                        <th className="px-3 py-2">Temps de réaction</th>
                        <th className="px-3 py-2">Enregistrement</th>
                      </tr>
                    </thead>
                    <tbody>
                      {res.map((item, i) => {
                        const rec = recordings.find((rc) => rc.phase === p && rc.index === i)
                        return (
                          <tr key={i} className="border-t border-gray-100">
                            <td className="px-3 py-2 font-arabic text-xl text-center" dir="rtl">{item.text}</td>
                            <td className="px-3 py-2 text-center">
                              {item.reactionMs != null
                                ? <span className="text-green-600 font-semibold">{fmtMs(item.reactionMs)}</span>
                                : <span className="text-orange-500">timeout</span>}
                            </td>
                            <td className="px-3 py-2 text-center">
                              {rec ? (
                                <div className="flex items-center gap-2 justify-center">
                                  <audio controls src={rec.url} className="h-8 w-28" />
                                  <a
                                    href={rec.url}
                                    download={`${PHASE_META[p].label.split('—')[0].trim()}_${i + 1}_${item.text}.webm`}
                                    className="px-2 py-1 bg-blue-100 hover:bg-blue-200 text-blue-700 rounded-lg text-xs font-semibold transition whitespace-nowrap"
                                  >
                                    💾
                                  </a>
                                </div>
                              ) : (
                                <span className="text-gray-400 text-xs">—</span>
                              )}
                            </td>
                          </tr>
                        )
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )
          })}

          {/* Actions */}
          <div className="flex flex-wrap gap-3 justify-center mt-6">
            <button onClick={() => exportResults(allResults, sessionMs, testTitle, testSubtitle)} className="px-6 py-3 bg-green-500 hover:bg-green-600 text-white font-bold rounded-2xl shadow-lg transition">
              📤 Télécharger Excel
            </button>
            {recordings.length > 0 && (
              <button
                onClick={() => {
                  recordings.forEach((rec) => {
                    const phaseName = PHASE_META[rec.phase]?.label.split('—')[0].trim() || rec.phase
                    const itemText = (allResults[rec.phase]?.[rec.index]?.text) || rec.index
                    const a = document.createElement('a')
                    a.href = rec.url
                    a.download = `${phaseName}_${rec.index + 1}_${itemText}.webm`
                    a.click()
                  })
                }}
                className="px-6 py-3 bg-pink-500 hover:bg-pink-600 text-white font-bold rounded-2xl shadow-lg transition"
              >
                🎙️ Télécharger tous les audios
              </button>
            )}
            <button onClick={() => setScreen('home')} className="px-6 py-3 bg-blue-400 hover:bg-blue-500 text-white font-bold rounded-2xl shadow-lg transition">
              🏠 Accueil
            </button>
            <button onClick={startSession} className="px-6 py-3 bg-purple-400 hover:bg-purple-500 text-white font-bold rounded-2xl shadow-lg transition">
              🔄 Recommencer
            </button>
          </div>
        </div>
      </div>
    )
  }

  return null
}
