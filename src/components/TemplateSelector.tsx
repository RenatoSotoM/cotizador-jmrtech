import { Check } from 'lucide-react'
import { TEMPLATES_META, type TemplateId } from '../types/quote'

interface TemplateSelectorProps {
  value: TemplateId
  onChange: (id: TemplateId) => void
}

export function TemplateSelector({ value, onChange }: TemplateSelectorProps) {
  return (
    <fieldset className="space-y-2.5">
      <legend className="text-sm font-semibold text-slate-800">Plantilla A4</legend>
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-3 gap-2.5">
        {TEMPLATES_META.map((tpl) => {
          const selected = value === tpl.id
          return (
            <button
              key={tpl.id}
              type="button"
              onClick={() => onChange(tpl.id)}
              aria-pressed={selected}
              className={`group relative flex flex-col items-start rounded-xl border p-3 text-left transition-all min-h-[76px] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-600 ${
                selected
                  ? 'border-blue-600 bg-blue-50/70 ring-1 ring-blue-600 shadow-xs'
                  : 'border-slate-200 bg-white hover:border-slate-300 hover:bg-slate-50/70'
              }`}
            >
              <div className="flex w-full items-center justify-between gap-2">
                <span className="inline-flex items-center gap-1.5">
                  <span
                    className="h-3 w-3 rounded-full shrink-0 ring-1 ring-black/10"
                    style={{ backgroundColor: tpl.accentHex }}
                  />
                  <span className="text-xs font-medium uppercase tracking-wider text-slate-500">
                    {tpl.badge}
                  </span>
                </span>
                {selected && (
                  <span className="flex h-5 w-5 items-center justify-center rounded-full bg-blue-600 text-white">
                    <Check className="h-3 w-3" />
                  </span>
                )}
              </div>
              <span className="mt-1.5 text-sm font-semibold text-slate-900 leading-tight">{tpl.nombre}</span>
              <span className="mt-0.5 text-xs text-slate-500 leading-snug">{tpl.subtitulo}</span>
            </button>
          )
        })}
      </div>
    </fieldset>
  )
}
