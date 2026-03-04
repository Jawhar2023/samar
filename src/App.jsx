import { useState, useEffect, useRef } from 'react'
import * as XLSX from 'xlsx'

// 28 Arabic letters dataset — extend with { letter, name, transliteration, type?: 'letter'|'word' }
const ARABIC_LETTERS = [
  { letter: 'ا', name: 'أَلِف', transliteration: 'alif' },
  { letter: 'ب', name: 'بَاء', transliteration: 'bāʾ' },
  { letter: 'ت', name: 'تَاء', transliteration: 'tāʾ' },
  { letter: 'ث', name: 'ثَاء', transliteration: 'thāʾ' },
  { letter: 'ج', name: 'جِيم', transliteration: 'jīm' },
  { letter: 'ح', name: 'حَاء', transliteration: 'ḥāʾ' },
  { letter: 'خ', name: 'خَاء', transliteration: 'khāʾ' },
  { letter: 'د', name: 'دَال', transliteration: 'dāl' },
  { letter: 'ذ', name: 'ذَال', transliteration: 'dhāl' },
  { letter: 'ر', name: 'رَاء', transliteration: 'rāʾ' },
  { letter: 'ز', name: 'زَاي', transliteration: 'zāy' },
  { letter: 'س', name: 'سِين', transliteration: 'sīn' },
  { letter: 'ش', name: 'شِين', transliteration: 'shīn' },
  { letter: 'ص', name: 'صَاد', transliteration: 'ṣād' },
  { letter: 'ض', name: 'ضَاد', transliteration: 'ḍād' },
  { letter: 'ط', name: 'طَاء', transliteration: 'ṭāʾ' },
  { letter: 'ظ', name: 'ظَاء', transliteration: 'ẓāʾ' },
  { letter: 'ع', name: 'عَيْن', transliteration: 'ʿayn' },
  { letter: 'غ', name: 'غَيْن', transliteration: 'ghayn' },
  { letter: 'ف', name: 'فَاء', transliteration: 'fāʾ' },
  { letter: 'ق', name: 'قَاف', transliteration: 'qāf' },
  { letter: 'ك', name: 'كَاف', transliteration: 'kāf' },
  { letter: 'ل', name: 'لَام', transliteration: 'lām' },
  { letter: 'م', name: 'مِيم', transliteration: 'mīm' },
  { letter: 'ن', name: 'نُون', transliteration: 'nūn' },
  { letter: 'ه', name: 'هَاء', transliteration: 'hāʾ' },
  { letter: 'و', name: 'وَاو', transliteration: 'wāw' },
  { letter: 'ي', name: 'يَاء', transliteration: 'yāʾ' },
]

// Lookup for letter names (when importing from Excel without name column)
const LETTER_NAME_MAP = Object.fromEntries(ARABIC_LETTERS.map((l) => [l.letter, l.name]))
const LETTER_TRANS_MAP = Object.fromEntries(ARABIC_LETTERS.map((l) => [l.letter, l.transliteration]))

// Parse Excel file: expects columns "letter" and/or "word", optional "name", "transliteration"
function parseExcelFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result)
        const workbook = XLSX.read(data, { type: 'array' })
        const sheet = workbook.Sheets[workbook.SheetNames[0]]
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' })
        if (!rows.length) {
          resolve([])
          return
        }
        const headers = rows[0].map((h) => String(h || '').trim().toLowerCase())
        const letterCol = headers.findIndex((h) => h === 'letter' || h === 'حرف')
        const wordCol = headers.findIndex((h) => h === 'word' || h === 'كلمة')
        const nameCol = headers.findIndex((h) => h === 'name' || h === 'اسم')
        const transCol = headers.findIndex((h) => h === 'transliteration' || h === 'نقحرة')

        const items = []
        for (let i = 1; i < rows.length; i++) {
          const row = rows[i]
          const letter = letterCol >= 0 ? String(row[letterCol] || '').trim() : ''
          const word = wordCol >= 0 ? String(row[wordCol] || '').trim() : ''
          const name = nameCol >= 0 ? String(row[nameCol] || '').trim() : ''
          const transliteration = transCol >= 0 ? String(row[transCol] || '').trim() : ''

          if (letter) {
            items.push({
              letter,
              name: name || LETTER_NAME_MAP[letter] || letter,
              transliteration: transliteration || LETTER_TRANS_MAP[letter] || '',
              type: 'letter',
            })
          } else if (word) {
            items.push({
              letter: word,
              name: name || word,
              transliteration: transliteration || '',
              type: 'word',
            })
          }
        }
        resolve(items)
      } catch (err) {
        reject(err)
      }
    }
    reader.onerror = () => reject(new Error('Failed to read file'))
    reader.readAsArrayBuffer(file)
  })
}

// Strip Arabic diacritics/tashkeel for matching
function normalizeArabic(str) {
  if (!str || typeof str !== 'string') return ''
  return str
    .normalize('NFD')
    .replace(/[\u064B-\u065F\u0670]/g, '') // Remove tashkeel
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase()
}

// Check if recognized speech matches expected letter name
function matchesLetter(recognized, expectedName) {
  const normRec = normalizeArabic(recognized)
  const normExp = normalizeArabic(expectedName)
  if (!normRec || !normExp) return false
  // Accept if recognized contains the letter name or vice versa
  if (normRec.includes(normExp)) return true
  if (normExp.includes(normRec)) return true
  // Phonetic variants: strip to base letters for fuzzy match
  const baseRec = normRec.replace(/[^\u0600-\u06FF]/g, '')
  const baseExp = normExp.replace(/[^\u0600-\u06FF]/g, '')
  return baseRec.includes(baseExp) || baseExp.includes(baseRec)
}

function formatTime(seconds) {
  const m = Math.floor(seconds / 60)
  const s = seconds % 60
  return `${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`
}

export default function App() {
  const [currentIndex, setCurrentIndex] = useState(0)
  const [isRunning, setIsRunning] = useState(false)
  const [isPaused, setIsPaused] = useState(false)
  const [sessionSeconds, setSessionSeconds] = useState(0)
  const [wordSeconds, setWordSeconds] = useState(0)
  const [results, setResults] = useState([])
  const [feedback, setFeedback] = useState(null)
  const [micAllowed, setMicAllowed] = useState(null)
  const [showResults, setShowResults] = useState(false)
  const [listening, setListening] = useState(false)
  const [customList, setCustomList] = useState(null)
  const [importError, setImportError] = useState(null)
  const [lastReactionTime, setLastReactionTime] = useState(null)

  const recognitionRef = useRef(null)
  const sessionIntervalRef = useRef(null)
  const wordIntervalRef = useRef(null)

  const list = customList && customList.length > 0 ? customList : ARABIC_LETTERS
  const currentItem = list[currentIndex]
  const isDone = currentIndex >= list.length

  // Initialize Speech Recognition
  useEffect(() => {
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition
    if (!SpeechRecognition) {
      setMicAllowed(false)
      return
    }
    const recognition = new SpeechRecognition()
    recognition.continuous = true
    recognition.interimResults = true
    recognition.lang = 'ar-SA'
    recognition.maxAlternatives = 3

    recognition.onresult = (event) => {
      if (!isRunning || isPaused || !currentItem) return
      const last = event.results.length - 1
      const transcript = event.results[last][0].transcript
      if (event.results[last].isFinal && transcript) {
        const match = matchesLetter(transcript, currentItem.name)
        console.log('[Speech]', { recognized: transcript, expected: currentItem.name, match })
        if (match) {
          setLastReactionTime(wordSeconds)
          setFeedback('correct')
          setResults((r) => [...r, { index: currentIndex, correct: true, time: wordSeconds }])
          if (recognitionRef.current) recognitionRef.current.stop()
          setListening(false)
          setTimeout(() => {
            setFeedback(null)
            setWordSeconds(0)
            setCurrentIndex((i) => i + 1)
          }, 800)
        }
      }
    }

    recognition.onerror = (e) => {
      if (e.error === 'not-allowed' || e.error === 'permission-denied') {
        setMicAllowed(false)
      }
      setListening(false)
    }

    recognitionRef.current = recognition
    return () => {
      if (recognitionRef.current) recognitionRef.current.abort()
    }
  }, [isRunning, isPaused, currentIndex, currentItem, wordSeconds])

  // Session timer
  useEffect(() => {
    if (!isRunning || isPaused) return
    sessionIntervalRef.current = setInterval(() => {
      setSessionSeconds((s) => s + 1)
    }, 1000)
    return () => clearInterval(sessionIntervalRef.current)
  }, [isRunning, isPaused])

  // Restart recognition when advancing to next letter
  useEffect(() => {
    if (isRunning && !isPaused && micAllowed && currentItem && recognitionRef.current && !listening) {
      try {
        recognitionRef.current.start()
        setListening(true)
      } catch (e) {
        // Ignore if already started
      }
    }
  }, [currentIndex, isRunning, isPaused, micAllowed, currentItem, listening])

  // Per-word 3 second timer
  useEffect(() => {
    if (!isRunning || isPaused || !currentItem || isDone) return
    setWordSeconds(0)
    wordIntervalRef.current = setInterval(() => {
      setWordSeconds((s) => {
        if (s >= 2) {
          clearInterval(wordIntervalRef.current)
          setLastReactionTime(3)
          setResults((r) => [...r, { index: currentIndex, correct: false, time: 3, skipped: true }])
          setFeedback('wrong')
          setListening(false)
          if (recognitionRef.current) recognitionRef.current.stop()
          setTimeout(() => {
            setFeedback(null)
            setCurrentIndex((i) => i + 1)
          }, 800)
          return 0
        }
        return s + 1
      })
    }, 1000)
    return () => clearInterval(wordIntervalRef.current)
  }, [isRunning, isPaused, currentIndex, currentItem, isDone])

  const handleStart = () => {
    if (micAllowed === null && (window.SpeechRecognition || window.webkitSpeechRecognition)) {
      navigator.mediaDevices
        .getUserMedia({ audio: true })
        .then(() => {
          setMicAllowed(true)
          startSession()
        })
        .catch(() => {
          setMicAllowed(false)
          startSession()
        })
    } else {
      startSession()
    }
  }

  const startSession = () => {
    setCurrentIndex(0)
    setSessionSeconds(0)
    setWordSeconds(0)
    setResults([])
    setShowResults(false)
    setFeedback(null)
    setIsRunning(true)
    setIsPaused(false)
    if (micAllowed && recognitionRef.current) {
      recognitionRef.current.start()
      setListening(true)
    }
  }

  const handleStop = () => {
    setIsPaused(true)
    setIsRunning(false)
    setListening(false)
    if (recognitionRef.current) recognitionRef.current.stop()
    clearInterval(sessionIntervalRef.current)
    clearInterval(wordIntervalRef.current)
  }

  const handleReset = () => {
    handleStop()
    setCurrentIndex(0)
    setSessionSeconds(0)
    setWordSeconds(0)
    setResults([])
    setShowResults(false)
    setFeedback(null)
    setLastReactionTime(null)
  }

  const handleImportExcel = async (e) => {
    const file = e.target.files?.[0]
    if (!file) return
    setImportError(null)
    try {
      const items = await parseExcelFile(file)
      if (items.length === 0) {
        setImportError('Aucun élément trouvé. Vérifiez les colonnes "letter" ou "word".')
        return
      }
      setCustomList(items)
      handleReset()
    } catch (err) {
      setImportError(err.message || 'Erreur lors de l\'import.')
    }
    e.target.value = ''
  }

  const handleUseDefaultList = () => {
    setCustomList(null)
    setImportError(null)
    handleReset()
  }

  const handleDownloadSample = () => {
    const letterData = [['letter', 'name', 'transliteration'], ['ا', 'أَلِف', 'alif'], ['ب', 'بَاء', 'bāʾ']]
    const wordData = [['word', 'name', 'transliteration'], ['كِتَاب', 'كِتَاب', 'kitāb'], ['مَدْرَسَة', 'مَدْرَسَة', 'madrasa']]
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(letterData), 'letters')
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(wordData), 'words')
    XLSX.writeFile(wb, 'samar_import_sample.xlsx')
  }

  const handleNext = () => {
    if (!currentItem) return
    setResults((r) => [...r, { index: currentIndex, correct: false, time: wordSeconds, skipped: true }])
    setFeedback('wrong')
    setListening(false)
    if (recognitionRef.current) recognitionRef.current.stop()
    setTimeout(() => {
      setFeedback(null)
      setWordSeconds(0)
      setCurrentIndex((i) => i + 1)
    }, 500)
  }

  const handleManualCorrect = () => {
    if (!currentItem) return
    setLastReactionTime(wordSeconds)
    setFeedback('correct')
    setResults((r) => [...r, { index: currentIndex, correct: true, time: wordSeconds }])
    setTimeout(() => {
      setFeedback(null)
      setWordSeconds(0)
      setCurrentIndex((i) => i + 1)
    }, 800)
  }

  const handleManualWrong = () => {
    if (!currentItem) return
    setLastReactionTime(wordSeconds)
    setFeedback('wrong')
    setResults((r) => [...r, { index: currentIndex, correct: false, time: wordSeconds }])
    setTimeout(() => {
      setFeedback(null)
      setWordSeconds(0)
      setCurrentIndex((i) => i + 1)
    }, 800)
  }

  // Show results when done
  useEffect(() => {
    if (isDone && list.length > 0) {
      handleStop()
      setShowResults(true)
    }
  }, [isDone, list.length])

  // Results screen
  if (showResults) {
    const correctCount = results.filter((r) => r.correct).length
    const totalCount = results.length
    const avgTime = totalCount > 0
      ? results.reduce((a, r) => a + (r.time || 0), 0) / totalCount
      : 0

    return (
      <div className="min-h-screen flex items-center justify-center p-4">
        <div className="bg-white/90 backdrop-blur rounded-3xl shadow-xl p-8 max-w-md w-full text-center">
          <h2 className="font-arabic text-2xl text-gray-800 mb-6" dir="rtl">
            النتائج — Résultats
          </h2>
          <div className="space-y-4 text-lg">
            <p>
              <span className="font-semibold">الوقت الإجمالي / Temps total:</span>{' '}
              {formatTime(sessionSeconds)}
            </p>
            <p>
              <span className="font-semibold">النتيجة / Score:</span> {correctCount} / {totalCount}
            </p>
            <p>
              <span className="font-semibold">Temps de réaction moyen / متوسط وقت الاستجابة:</span>{' '}
              {avgTime.toFixed(1)} s
            </p>
            <p>
              <span className="font-semibold">Temps de réaction le plus rapide:</span>{' '}
              {totalCount > 0
                ? Math.min(...results.map((r) => r.time ?? 999)).toFixed(1)
                : '—'}{' '}
              s
            </p>
          </div>
          <button
            onClick={() => {
              setShowResults(false)
              handleReset()
              handleStart()
            }}
            className="mt-8 px-8 py-3 bg-blue-400 hover:bg-blue-500 text-white font-bold rounded-2xl shadow-lg transition"
          >
            إعادة / Recommencer
          </button>
        </div>
      </div>
    )
  }

  return (
    <div className="min-h-screen flex items-center justify-center p-4">
      <div className="bg-white/90 backdrop-blur rounded-3xl shadow-2xl p-8 max-w-lg w-full">
        <h1 className="font-arabic text-2xl md:text-3xl text-gray-800 mb-6 text-right" dir="rtl">
          إِقْرَأْ أَسْمَاءُ هَذِهِ الْحُرُوف
        </h1>

        {/* Import Excel */}
        {!isRunning && (
          <div className="mb-4 p-4 bg-gray-50 rounded-2xl">
            <p className="text-sm text-gray-600 mb-2 font-sans">
              Import Excel: colonnes &quot;letter&quot; (حرف) ou &quot;word&quot; (كلمة). Optionnel: &quot;name&quot;, &quot;transliteration&quot;.
            </p>
            <div className="flex flex-wrap gap-2">
              <label className="px-4 py-2 bg-amber-100 hover:bg-amber-200 text-amber-800 font-semibold rounded-xl cursor-pointer transition">
                📂 Importer Excel
                <input
                  type="file"
                  accept=".xlsx,.xls"
                  onChange={handleImportExcel}
                  className="hidden"
                />
              </label>
              {customList && (
                <button
                  onClick={handleUseDefaultList}
                  className="px-4 py-2 bg-gray-200 hover:bg-gray-300 text-gray-700 font-semibold rounded-xl transition"
                >
                  Liste par défaut ({ARABIC_LETTERS.length} lettres)
                </button>
              )}
              <button
                onClick={handleDownloadSample}
                className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold rounded-xl transition"
              >
                📥 Exemple Excel
              </button>
            </div>
            {customList && (
              <p className="mt-2 text-sm text-green-600 font-sans">
                ✓ {customList.length} élément(s) importé(s)
              </p>
            )}
            {importError && (
              <p className="mt-2 text-sm text-red-600 font-sans">{importError}</p>
            )}
          </div>
        )}

        {/* Session timer */}
        <div className="bg-gray-100 rounded-2xl p-4 mb-4 text-center">
          <span className="text-4xl font-bold text-gray-700 tabular-nums">
            {formatTime(sessionSeconds)}
          </span>
        </div>

        {/* Letter display */}
        <div
          className={`bg-gray-100 rounded-2xl p-8 mb-4 text-center transition-all duration-300 ${
            feedback === 'correct' ? 'ring-4 ring-green-400' : ''
          } ${feedback === 'wrong' ? 'ring-4 ring-red-400' : ''}`}
        >
          <p className="font-arabic text-lg text-gray-600 mb-2" dir="rtl">
            {currentItem?.type === 'word' ? 'كلمة' : 'حرف'}
          </p>
          {currentItem ? (
            <div
              key={currentIndex}
              className="font-arabic text-7xl md:text-8xl text-gray-800 animate-fade-in"
              dir="rtl"
            >
              {currentItem.letter}
            </div>
          ) : (
            <div className="h-24 flex items-center justify-center">
              <div className="w-16 h-1 bg-gray-300 rounded" />
            </div>
          )}
          {!isRunning && list.length > 0 && (
            <p className="mt-2 text-gray-500 text-sm font-sans">
              {customList
                ? `${list.length} élément(s) importé(s). Clique sur 'Démarrer'.`
                : "Liste 1 sélectionnée. Clique sur 'Démarrer'."}
            </p>
          )}
          {currentItem && (
            <p className="mt-2 text-sm text-gray-500 font-sans">
              {currentItem.transliteration}
            </p>
          )}
          {feedback && (
            <div className="mt-2 flex flex-col items-center gap-1">
              <span className="text-4xl animate-slide-up">
                {feedback === 'correct' ? '✅' : '❌'}
              </span>
              {lastReactionTime != null && (
                <span className="text-sm text-gray-600 font-sans">
                  Temps de réaction / وقت الاستجابة: {lastReactionTime} s
                </span>
              )}
            </div>
          )}
        </div>

        {/* Mic indicator */}
        {isRunning && !isPaused && currentItem && (
          <div className="flex flex-col items-center mb-4">
            <div
              className={`flex gap-1 items-end h-12 justify-center ${
                listening ? 'animate-pulse-slow' : 'opacity-50'
              }`}
            >
              {[0, 1, 2, 3, 4].map((i) => (
                <div
                  key={i}
                  className={`w-2 rounded-full bg-pink-400 min-h-[12px] ${
                    listening ? 'animate-wave-bar' : ''
                  }`}
                  style={{
                    animationDelay: listening ? `${i * 0.15}s` : undefined,
                  }}
                />
              ))}
            </div>
            <span className="mt-1 text-sm text-gray-600">
              {listening ? '🎤 Écoute...' : 'En attente...'}
            </span>
          </div>
        )}

        {/* Manual fallback when mic denied */}
        {micAllowed === false && isRunning && currentItem && (
          <div className="flex gap-3 justify-center mb-4">
            <button
              onClick={handleManualCorrect}
              className="px-6 py-2 bg-green-400 hover:bg-green-500 text-white font-bold rounded-xl"
            >
              ✅ Correct
            </button>
            <button
              onClick={handleManualWrong}
              className="px-6 py-2 bg-red-400 hover:bg-red-500 text-white font-bold rounded-xl"
            >
              ❌ Wrong
            </button>
          </div>
        )}

        {/* Controls */}
        <div className="flex flex-wrap gap-3 justify-center">
          <button
            onClick={handleStart}
            disabled={isRunning && !isPaused}
            className="px-6 py-3 bg-blue-400 hover:bg-blue-500 disabled:opacity-50 text-white font-bold rounded-2xl shadow-lg transition"
          >
            Démarrer
          </button>
          <button
            onClick={handleStop}
            disabled={!isRunning}
            className="px-6 py-3 bg-red-400 hover:bg-red-500 disabled:opacity-50 text-white font-bold rounded-2xl shadow-lg transition"
          >
            Stop
          </button>
          <button
            onClick={handleReset}
            className="px-6 py-3 bg-gray-300 hover:bg-gray-400 text-gray-800 font-bold rounded-2xl shadow-lg transition"
          >
            Reset
          </button>
          <button
            onClick={handleNext}
            disabled={!isRunning || !currentItem}
            className="px-6 py-3 bg-green-400 hover:bg-green-500 disabled:opacity-50 text-white font-bold rounded-2xl shadow-lg transition w-full md:w-auto"
          >
            التالي
          </button>
        </div>

        <p className="mt-6 text-center text-sm text-gray-500">
          Chaque lettre dure au max 3 secondes : clique sinon ça passe automatiquement.
        </p>
      </div>
    </div>
  )
}
