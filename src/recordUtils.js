import * as XLSX from 'xlsx'

/**
 * Export session record to Excel file.
 * Format matches what parseRecordFile expects.
 * @param {{ results: Array<{index: number, correct: boolean, time?: number, skipped?: boolean}>, list: Array<{letter: string, name: string}>, sessionSeconds: number }}
 */
export function exportRecordToExcel({ results, list, sessionSeconds }) {
  const correctCount = results.filter((r) => r.correct).length
  const totalCount = results.length
  const avgTime =
    totalCount > 0
      ? (results.reduce((a, r) => a + (r.time ?? 0), 0) / totalCount).toFixed(2)
      : ''
  const fastestTime =
    totalCount > 0 ? Math.min(...results.map((r) => r.time ?? 999)).toFixed(2) : ''
  const date = new Date().toISOString()

  const reactionTimesRows = [
    ['letter', 'name', 'correct', 'reaction_time_s', 'skipped'],
    ...results.map((r) => {
      const item = list[r.index]
      return [
        item?.letter ?? '',
        item?.name ?? '',
        r.correct,
        (r.time ?? 0).toFixed(2),
        r.skipped ?? false,
      ]
    }),
  ]

  const summaryRows = [
    ['total_time_s', 'score_correct', 'score_total', 'avg_reaction_time_s', 'fastest_reaction_time_s', 'date'],
    [sessionSeconds, correctCount, totalCount, avgTime, fastestTime, date],
  ]

  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(reactionTimesRows), 'reaction_times')
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(summaryRows), 'summary')

  const dateStr = date.slice(0, 19).replace(/[:T]/g, '-')
  XLSX.writeFile(wb, `samar_record_${dateStr}.xlsx`)
}

/**
 * Parse an exported record Excel file.
 * Expects sheets: "reaction_times" (letter, name, correct, reaction_time_s, skipped) and "summary" (total_time_s, score_correct, score_total, avg_reaction_time_s, fastest_reaction_time_s, date).
 * @param {File} file
 * @returns {Promise<{ results: Array<{letter: string, name: string, correct: boolean, reaction_time_s: number, skipped: boolean}>, summary: { total_time_s: number, score_correct: number, score_total: number, avg_reaction_time_s: number, fastest_reaction_time_s: number, date: string } }>}
 */
export function parseRecordFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result)
        const workbook = XLSX.read(data, { type: 'array' })

        const rtSheet = workbook.Sheets['reaction_times'] || workbook.Sheets[workbook.SheetNames[0]]
        const summarySheet = workbook.Sheets['summary'] || workbook.Sheets[workbook.SheetNames[1]]

        if (!rtSheet) {
          reject(new Error('Feuille "reaction_times" introuvable.'))
          return
        }

        const rtRows = XLSX.utils.sheet_to_json(rtSheet, { header: 1, defval: '' })
        if (rtRows.length < 2) {
          reject(new Error('Aucune donnée dans reaction_times.'))
          return
        }

        const rtHeaders = rtRows[0].map((h) => String(h || '').trim().toLowerCase())
        const letterCol = rtHeaders.findIndex((h) => h === 'letter')
        const nameCol = rtHeaders.findIndex((h) => h === 'name')
        const correctCol = rtHeaders.findIndex((h) => h === 'correct')
        const timeCol = rtHeaders.findIndex((h) => h === 'reaction_time_s')
        const skippedCol = rtHeaders.findIndex((h) => h === 'skipped')

        if (letterCol < 0 || correctCol < 0 || timeCol < 0) {
          reject(new Error('Colonnes requises: letter, correct, reaction_time_s.'))
          return
        }

        const results = []
        for (let i = 1; i < rtRows.length; i++) {
          const row = rtRows[i]
          const letter = String(row[letterCol] ?? '').trim()
          if (!letter) continue

          const name = nameCol >= 0 ? String(row[nameCol] ?? '').trim() : letter
          const correct = row[correctCol] === true || String(row[correctCol]).toLowerCase() === 'true' || String(row[correctCol]).toLowerCase() === 'oui'
          const reaction_time_s = parseFloat(row[timeCol]) || 0
          const skipped = row[skippedCol] === true || String(row[skippedCol]).toLowerCase() === 'true' || String(row[skippedCol]).toLowerCase() === 'oui'

          results.push({ letter, name, correct, reaction_time_s, skipped })
        }

        let summary = {
          total_time_s: 0,
          score_correct: 0,
          score_total: results.length,
          avg_reaction_time_s: 0,
          fastest_reaction_time_s: 0,
          date: '',
        }

        if (summarySheet) {
          const sumRows = XLSX.utils.sheet_to_json(summarySheet, { header: 1, defval: '' })
          if (sumRows.length >= 2) {
            const sumHeaders = sumRows[0].map((h) => String(h || '').trim().toLowerCase())
            const totalTimeCol = sumHeaders.findIndex((h) => h === 'total_time_s')
            const scoreCorrectCol = sumHeaders.findIndex((h) => h === 'score_correct')
            const scoreTotalCol = sumHeaders.findIndex((h) => h === 'score_total')
            const avgCol = sumHeaders.findIndex((h) => h === 'avg_reaction_time_s')
            const fastestCol = sumHeaders.findIndex((h) => h === 'fastest_reaction_time_s')
            const dateCol = sumHeaders.findIndex((h) => h === 'date')

            const row = sumRows[1]
            if (totalTimeCol >= 0) summary.total_time_s = parseFloat(row[totalTimeCol]) || 0
            if (scoreCorrectCol >= 0) summary.score_correct = parseInt(row[scoreCorrectCol], 10) || 0
            if (scoreTotalCol >= 0) summary.score_total = parseInt(row[scoreTotalCol], 10) || results.length
            if (avgCol >= 0) summary.avg_reaction_time_s = parseFloat(row[avgCol]) || 0
            if (fastestCol >= 0) summary.fastest_reaction_time_s = parseFloat(row[fastestCol]) || 0
            if (dateCol >= 0) summary.date = String(row[dateCol] ?? '').trim()
          }
        }

        if (results.length > 0 && (!summary.total_time_s || !summary.score_correct)) {
          summary.total_time_s = results.reduce((a, r) => a + r.reaction_time_s, 0)
          summary.score_correct = results.filter((r) => r.correct).length
          summary.score_total = results.length
          summary.avg_reaction_time_s = summary.total_time_s / results.length
          summary.fastest_reaction_time_s = Math.min(...results.map((r) => r.reaction_time_s))
        }

        resolve({ results, summary })
      } catch (err) {
        reject(err)
      }
    }
    reader.onerror = () => reject(new Error('Échec de la lecture du fichier.'))
    reader.readAsArrayBuffer(file)
  })
}
