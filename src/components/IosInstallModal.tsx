import { Share, PlusSquare, X } from 'lucide-react'
import { useEffect, useRef } from 'react'

interface IosInstallModalProps {
  open: boolean
  onClose: () => void
}

export function IosInstallModal({ open, onClose }: IosInstallModalProps) {
  const dialogRef = useRef<HTMLDialogElement>(null)

  useEffect(() => {
    const dialog = dialogRef.current
    if (!dialog) return
    if (open && !dialog.open) dialog.showModal()
    else if (!open && dialog.open) dialog.close()
  }, [open])

  return (
    <dialog
      ref={dialogRef}
      onClose={onClose}
      onClick={(e) => {
        if (e.target === dialogRef.current) onClose()
      }}
      className="m-auto w-[min(92vw,400px)] rounded-2xl border border-slate-200 bg-white p-5 text-slate-900 shadow-2xl backdrop:bg-slate-950/60"
    >
      <div className="flex items-start justify-between gap-3">
        <div>
          <h2 className="text-base font-bold text-slate-900">Instalar en iPhone / iPad</h2>
          <p className="mt-0.5 text-xs text-slate-500">Úsala como app incluso sin internet.</p>
        </div>
        <button
          type="button"
          onClick={onClose}
          aria-label="Cerrar guía"
          className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100"
        >
          <X className="h-4 w-4" />
        </button>
      </div>

      <ol className="mt-4 space-y-3 text-sm text-slate-700">
        <li className="flex items-center gap-3 rounded-xl bg-slate-50 p-3">
          <Share className="h-5 w-5 shrink-0 text-blue-600" />
          <span>
            1. Toca el botón <strong>Compartir</strong> en la barra de Safari.
          </span>
        </li>
        <li className="flex items-center gap-3 rounded-xl bg-slate-50 p-3">
          <PlusSquare className="h-5 w-5 shrink-0 text-blue-600" />
          <span>
            2. Selecciona <strong>Agregar a pantalla de inicio</strong> y confirma.
          </span>
        </li>
      </ol>

      <button
        type="button"
        onClick={onClose}
        className="mt-4 w-full min-h-[44px] rounded-xl bg-slate-900 text-sm font-semibold text-white hover:bg-slate-800"
      >
        Entendido
      </button>
    </dialog>
  )
}
