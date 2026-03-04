# Samar — إِقْرَأْ أَسْمَاءُ هَذِهِ الْحُرُوف

Arabic letter pronunciation practice app for children (ages 4–10).

## Features

- **Letter display** — Shows Arabic letters one at a time with "حرف" label
- **Speech recognition** — Uses Web Speech API (ar-SA) to listen and match pronunciation
- **3-second timer** — Auto-advances if the child doesn't speak in time
- **Score & feedback** — ✅/❌ instant feedback, total time, correct/skipped count
- **Controls** — Démarrer, Stop, Reset, التالي (Next)
- **Results screen** — Summary: total time, score, average time per letter
- **Fallback** — Manual Correct/Wrong buttons if microphone is denied

## Run

```bash
npm install
npm run dev
```

Open http://localhost:5173/

## Build

```bash
npm run build
```

## Tech

- React + Vite
- Tailwind CSS
- Web Speech API (SpeechRecognition)
- Amiri + Nunito fonts (Google Fonts)
