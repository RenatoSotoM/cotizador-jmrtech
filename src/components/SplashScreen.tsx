import { useEffect, useState } from 'react'

export function SplashScreen() {
  const [phase, setPhase] = useState<'visible' | 'fading' | 'done'>('visible')

  useEffect(() => {
    const fadeTimer = window.setTimeout(() => setPhase('fading'), 550)
    const doneTimer = window.setTimeout(() => setPhase('done'), 850)
    return () => {
      window.clearTimeout(fadeTimer)
      window.clearTimeout(doneTimer)
    }
  }, [])

  if (phase === 'done') return null

  return (
    <div
      aria-hidden="true"
      className={`fixed inset-0 z-50 flex flex-col items-center justify-center bg-slate-950 text-white transition-opacity duration-300 ${
        phase === 'fading' ? 'opacity-0 pointer-events-none' : 'opacity-100'
      }`}
    >
      <div className="flex flex-col items-center gap-3 px-6 text-center">
        <div className="flex h-12 w-12 items-center justify-center rounded-xl bg-blue-600/20 ring-1 ring-blue-400/30">
          <svg viewBox="0 0 32 32" className="h-7 w-7 text-blue-400" fill="none" stroke="currentColor" strokeWidth="2.2">
            <path d="M8 4h11l5 5v19a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2Z" />
            <path d="M19 4v5h5" />
            <path d="M10 15h10M10 20h7" strokeLinecap="round" />
          </svg>
        </div>
        <div>
          <p className="text-lg font-semibold tracking-tight text-white">JMR Cotizador</p>
          <p className="text-xs font-medium tracking-wide text-slate-400">JMR Tech · @jmrtech.cl</p>
        </div>
        <div className="mt-2 h-0.5 w-32 overflow-hidden rounded-full bg-slate-800">
          <div className="jmr-splash-bar h-full w-full bg-blue-500" />
        </div>
      </div>
    </div>
  )
}
