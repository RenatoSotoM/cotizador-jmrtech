import { Download, RotateCcw, Trash2, Upload, X } from 'lucide-react'
import { useEffect, useId, useRef, useState } from 'react'
import type { BusinessConfig } from '../types/quote'
import { formatFolio, resizeImageToBase64 } from '../utils/formatters'
import { parseImportedConfigJson, resetBusinessConfig } from '../utils/storage'

interface BusinessSettingsModalProps {
  open: boolean
  config: BusinessConfig
  onClose: () => void
  onSave: (next: BusinessConfig) => void
}

const ACCENT_PRESETS = ['#1e3a8a', '#18181b', '#d97706', '#334155', '#7c5c43', '#0f766e']

export function BusinessSettingsModal({ open, config, onClose, onSave }: BusinessSettingsModalProps) {
  if (!open) return null
  return <BusinessSettingsDialog key="open" config={config} onClose={onClose} onSave={onSave} />
}

function BusinessSettingsDialog({
  config,
  onClose,
  onSave,
}: Omit<BusinessSettingsModalProps, 'open'>) {
  const dialogRef = useRef<HTMLDialogElement>(null)
  const importInputRef = useRef<HTMLInputElement>(null)
  const logoInputRef = useRef<HTMLInputElement>(null)
  const [draft, setDraft] = useState<BusinessConfig>(config)
  const [statusMsg, setStatusMsg] = useState<string | null>(null)
  const [errorMsg, setErrorMsg] = useState<string | null>(null)
  const [confirmReset, setConfirmReset] = useState(false)
  const baseId = useId()

  useEffect(() => {
    const dialog = dialogRef.current
    if (dialog && !dialog.open) {
      dialog.showModal()
    }
  }, [])

  const handleLogoChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]
    if (!file) return
    setErrorMsg(null)
    try {
      const base64 = await resizeImageToBase64(file, 200)
      setDraft((prev) => ({ ...prev, logoBase64: base64 }))
      setStatusMsg('Logo optimizado (máx. 200×200px) listo para guardar.')
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'No se pudo procesar el logo.')
    } finally {
      e.target.value = ''
    }
  }

  const handleExportJson = () => {
    const blob = new Blob([JSON.stringify(draft, null, 2)], { type: 'application/json' })
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = 'jmr-cotizador-config.json'
    a.click()
    URL.revokeObjectURL(url)
    setStatusMsg('Configuración exportada en formato .json')
  }

  const handleImportJson = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]
    if (!file) return
    setErrorMsg(null)
    try {
      const text = await file.text()
      const imported = parseImportedConfigJson(text)
      setDraft(imported)
      setStatusMsg('Configuración importada. Presiona "Guardar datos" para aplicarla.')
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Archivo JSON inválido.')
    } finally {
      e.target.value = ''
    }
  }

  const handleReset = () => {
    const empty = resetBusinessConfig()
    setDraft(empty)
    onSave(empty)
    setConfirmReset(false)
    setStatusMsg('Datos restablecidos.')
  }

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault()
    onSave(draft)
    onClose()
  }

  return (
    <dialog
      ref={dialogRef}
      onClose={onClose}
      onClick={(e) => {
        if (e.target === dialogRef.current) onClose()
      }}
      className="m-auto w-[min(95vw,680px)] max-h-[90svh] rounded-2xl border border-slate-200 bg-white p-0 text-slate-900 shadow-2xl backdrop:bg-slate-950/60 backdrop:backdrop-blur-xs"
    >
      <form onSubmit={handleSubmit} className="flex max-h-[90svh] flex-col">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-4">
          <div>
            <h2 className="text-lg font-bold text-slate-900">Mis datos del negocio</h2>
            <p className="text-xs text-slate-500">Se guardan localmente en este dispositivo (sin servidor).</p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Cerrar configuración"
            className="flex h-10 w-10 items-center justify-center rounded-lg text-slate-500 hover:bg-slate-100 hover:text-slate-800"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {/* Scrollable Content */}
        <div className="flex-1 space-y-5 overflow-y-auto px-5 py-5">
          {statusMsg && (
            <div role="status" className="rounded-lg bg-emerald-50 px-3.5 py-2.5 text-xs font-medium text-emerald-800 border border-emerald-200">
              {statusMsg}
            </div>
          )}
          {errorMsg && (
            <div role="alert" className="rounded-lg bg-red-50 px-3.5 py-2.5 text-xs font-medium text-red-800 border border-red-200">
              {errorMsg}
            </div>
          )}

          {/* Logo + Accent + Folio */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 rounded-xl border border-slate-200 bg-slate-50/70 p-4">
            <div className="flex items-center gap-3.5">
              <div className="flex h-16 w-16 shrink-0 items-center justify-center overflow-hidden rounded-xl border border-slate-200 bg-white">
                {draft.logoBase64 ? (
                  <img src={draft.logoBase64} alt="Logo del negocio" className="h-full w-full object-contain p-1" />
                ) : (
                  <span className="text-[11px] text-slate-400 text-center px-1">Sin logo</span>
                )}
              </div>
              <div className="flex flex-col gap-1.5">
                <span className="text-xs font-semibold text-slate-700">Logo (máx. 200×200px)</span>
                <div className="flex items-center gap-2">
                  <input
                    ref={logoInputRef}
                    type="file"
                    accept="image/*"
                    onChange={handleLogoChange}
                    className="hidden"
                    id={`${baseId}-logo`}
                  />
                  <button
                    type="button"
                    onClick={() => logoInputRef.current?.click()}
                    className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100"
                  >
                    Subir logo
                  </button>
                  {draft.logoBase64 && (
                    <button
                      type="button"
                      onClick={() => setDraft((p) => ({ ...p, logoBase64: null }))}
                      aria-label="Quitar logo"
                      className="rounded-lg p-1.5 text-slate-500 hover:bg-red-50 hover:text-red-600"
                    >
                      <Trash2 className="h-4 w-4" />
                    </button>
                  )}
                </div>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label htmlFor={`${baseId}-folio`} className="block text-xs font-semibold text-slate-700 mb-1">
                  Próximo folio
                </label>
                <input
                  id={`${baseId}-folio`}
                  type="number"
                  min={1}
                  inputMode="numeric"
                  value={draft.folioCorrelativo}
                  onChange={(e) =>
                    setDraft((p) => ({ ...p, folioCorrelativo: Math.max(1, Number(e.target.value) || 1) }))
                  }
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900"
                />
                <span className="mt-0.5 block text-[11px] text-slate-500">
                  Ej: {formatFolio(draft.folioCorrelativo)}
                </span>
              </div>

              <div>
                <label htmlFor={`${baseId}-accent`} className="block text-xs font-semibold text-slate-700 mb-1">
                  Color de acento
                </label>
                <div className="flex items-center gap-1.5">
                  <input
                    id={`${baseId}-accent`}
                    type="color"
                    value={draft.accentColor}
                    onChange={(e) => setDraft((p) => ({ ...p, accentColor: e.target.value }))}
                    className="h-9 w-10 cursor-pointer rounded border border-slate-300 bg-white p-0.5"
                  />
                  <div className="flex flex-wrap gap-1">
                    {ACCENT_PRESETS.slice(0, 4).map((hex) => (
                      <button
                        key={hex}
                        type="button"
                        onClick={() => setDraft((p) => ({ ...p, accentColor: hex }))}
                        aria-label={`Color ${hex}`}
                        className="h-5 w-5 rounded-full ring-1 ring-black/15"
                        style={{ backgroundColor: hex }}
                      />
                    ))}
                  </div>
                </div>
              </div>
            </div>
          </div>

          {/* Business Data */}
          <fieldset className="space-y-3">
            <legend className="text-sm font-semibold text-slate-800">Identificación del negocio</legend>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label htmlFor={`${baseId}-nombre`} className="block text-xs font-medium text-slate-700 mb-1">
                  Nombre o Razón Social
                </label>
                <input
                  id={`${baseId}-nombre`}
                  type="text"
                  autoComplete="organization"
                  placeholder="Ej: Servicios JMR SpA"
                  value={draft.nombre}
                  onChange={(e) => setDraft((p) => ({ ...p, nombre: e.target.value }))}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                />
              </div>
              <div>
                <label htmlFor={`${baseId}-rut`} className="block text-xs font-medium text-slate-700 mb-1">
                  RUT
                </label>
                <input
                  id={`${baseId}-rut`}
                  type="text"
                  placeholder="76.123.456-7"
                  value={draft.rut}
                  onChange={(e) => setDraft((p) => ({ ...p, rut: e.target.value }))}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                />
              </div>
              <div>
                <label htmlFor={`${baseId}-giro`} className="block text-xs font-medium text-slate-700 mb-1">
                  Giro / Rubro
                </label>
                <input
                  id={`${baseId}-giro`}
                  type="text"
                  placeholder="Mantención, diseño, eventos..."
                  value={draft.giro}
                  onChange={(e) => setDraft((p) => ({ ...p, giro: e.target.value }))}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                />
              </div>
              <div>
                <label htmlFor={`${baseId}-tel`} className="block text-xs font-medium text-slate-700 mb-1">
                  Teléfono / WhatsApp
                </label>
                <input
                  id={`${baseId}-tel`}
                  type="tel"
                  autoComplete="tel"
                  placeholder="+56 9 1234 5678"
                  value={draft.telefono}
                  onChange={(e) => setDraft((p) => ({ ...p, telefono: e.target.value }))}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                />
              </div>
              <div>
                <label htmlFor={`${baseId}-correo`} className="block text-xs font-medium text-slate-700 mb-1">
                  Correo electrónico
                </label>
                <input
                  id={`${baseId}-correo`}
                  type="email"
                  autoComplete="email"
                  placeholder="contacto@tunegocio.cl"
                  value={draft.correo}
                  onChange={(e) => setDraft((p) => ({ ...p, correo: e.target.value }))}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                />
              </div>
              <div>
                <label htmlFor={`${baseId}-dir`} className="block text-xs font-medium text-slate-700 mb-1">
                  Dirección
                </label>
                <input
                  id={`${baseId}-dir`}
                  type="text"
                  autoComplete="street-address"
                  placeholder="Av. Providencia 1234, Santiago"
                  value={draft.direccion}
                  onChange={(e) => setDraft((p) => ({ ...p, direccion: e.target.value }))}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                />
              </div>
            </div>
          </fieldset>

          {/* Bank Details */}
          <fieldset className="space-y-3">
            <legend className="text-sm font-semibold text-slate-800">Datos bancarios para transferencia</legend>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <label htmlFor={`${baseId}-banco`} className="block text-xs font-medium text-slate-700 mb-1">
                  Banco
                </label>
                <input
                  id={`${baseId}-banco`}
                  type="text"
                  placeholder="BancoEstado / BCI / Santander"
                  value={draft.banco}
                  onChange={(e) => setDraft((p) => ({ ...p, banco: e.target.value }))}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                />
              </div>
              <div>
                <label htmlFor={`${baseId}-tipocta`} className="block text-xs font-medium text-slate-700 mb-1">
                  Tipo de cuenta
                </label>
                <input
                  id={`${baseId}-tipocta`}
                  type="text"
                  placeholder="Cuenta Vista / Corriente"
                  value={draft.tipoCuenta}
                  onChange={(e) => setDraft((p) => ({ ...p, tipoCuenta: e.target.value }))}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                />
              </div>
              <div>
                <label htmlFor={`${baseId}-numcta`} className="block text-xs font-medium text-slate-700 mb-1">
                  N° de cuenta
                </label>
                <input
                  id={`${baseId}-numcta`}
                  type="text"
                  inputMode="numeric"
                  placeholder="123456789"
                  value={draft.numeroCuenta}
                  onChange={(e) => setDraft((p) => ({ ...p, numeroCuenta: e.target.value }))}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                />
              </div>
            </div>
          </fieldset>

          {/* Backup / Restore */}
          <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-3">
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={handleExportJson}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100"
              >
                <Download className="h-3.5 w-3.5" />
                Exportar .json
              </button>
              <input
                ref={importInputRef}
                type="file"
                accept="application/json,.json"
                onChange={handleImportJson}
                className="hidden"
              />
              <button
                type="button"
                onClick={() => importInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100"
              >
                <Upload className="h-3.5 w-3.5" />
                Importar .json
              </button>
            </div>

            {!confirmReset ? (
              <button
                type="button"
                onClick={() => setConfirmReset(true)}
                className="inline-flex items-center gap-1.5 rounded-lg px-2.5 py-1.5 text-xs font-medium text-red-600 hover:bg-red-50"
              >
                <RotateCcw className="h-3.5 w-3.5" />
                Restablecer datos
              </button>
            ) : (
              <div className="flex items-center gap-2">
                <span className="text-xs text-red-700 font-medium">¿Borrar todo?</span>
                <button
                  type="button"
                  onClick={handleReset}
                  className="rounded-lg bg-red-600 px-2.5 py-1 text-xs font-semibold text-white hover:bg-red-700"
                >
                  Sí, borrar
                </button>
                <button
                  type="button"
                  onClick={() => setConfirmReset(false)}
                  className="rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs text-slate-700"
                >
                  No
                </button>
              </div>
            )}
          </div>
        </div>

        {/* Footer */}
        <div className="flex items-center justify-end gap-2.5 border-t border-slate-200 bg-slate-50 px-5 py-3.5">
          <button
            type="button"
            onClick={onClose}
            className="min-h-[44px] rounded-xl border border-slate-300 bg-white px-4 text-sm font-medium text-slate-700 hover:bg-slate-100"
          >
            Cancelar
          </button>
          <button
            type="submit"
            className="min-h-[44px] rounded-xl bg-slate-900 px-5 text-sm font-semibold text-white hover:bg-slate-800"
          >
            Guardar datos
          </button>
        </div>
      </form>
    </dialog>
  )
}
