import { useEffect, useRef, useState } from 'react'
import type { BusinessConfig, QuoteData } from '../../types/quote'
import { QuoteA4Sheet } from './QuoteA4Sheet'

interface A4PreviewProps {
  quote: QuoteData
  business: BusinessConfig
}

const A4_WIDTH_PX = 794
const A4_HEIGHT_PX = 1123

export function A4Preview({ quote, business }: A4PreviewProps) {
  const containerRef = useRef<HTMLDivElement>(null)
  const [scale, setScale] = useState(0.65)

  useEffect(() => {
    const el = containerRef.current
    if (!el) return

    const updateScale = () => {
      const availableWidth = el.clientWidth - 16
      if (availableWidth > 0) {
        const nextScale = Math.min(1, Math.max(0.32, availableWidth / A4_WIDTH_PX))
        setScale(nextScale)
      }
    }

    updateScale()
    const observer = new ResizeObserver(updateScale)
    observer.observe(el)
    return () => observer.disconnect()
  }, [])

  return (
    <div ref={containerRef} className="w-full flex flex-col items-center">
      <div
        className="relative overflow-hidden rounded-lg shadow-xl ring-1 ring-slate-900/10 bg-white"
        style={{
          width: `${Math.round(A4_WIDTH_PX * scale)}px`,
          height: `${Math.round(A4_HEIGHT_PX * scale)}px`,
        }}
      >
        <div
          style={{
            width: `${A4_WIDTH_PX}px`,
            minHeight: `${A4_HEIGHT_PX}px`,
            transform: `scale(${scale})`,
            transformOrigin: 'top left',
          }}
        >
          <QuoteA4Sheet quote={quote} business={business} />
        </div>
      </div>
    </div>
  )
}
