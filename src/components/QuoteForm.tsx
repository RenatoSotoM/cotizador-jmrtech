import { Plus, Trash2 } from 'lucide-react'
import { useId } from 'react'
import type { QuoteData, QuoteItem } from '../types/quote'
import { calculateItemTotal, calculateTotals, formatCLP } from '../utils/formatters'
import { createEmptyItem } from '../utils/storage'
import { TemplateSelector } from './TemplateSelector'

interface QuoteFormProps {
  quote: QuoteData
  onChange: (updater: (prev: QuoteData) => QuoteData) => void
}

const VALIDITY_OPTIONS = ['7 días', '15 días', '30 días', '45 días', '60 días']

export function QuoteForm({ quote, onChange }: QuoteFormProps) {
  const baseId = useId()
  const totals = calculateTotals(quote.items, quote.incluirIva)

  const updateClient = (field: keyof QuoteData['client'], value: string) => {
    onChange((prev) => ({
      ...prev,
      client: { ...prev.client, [field]: value },
    }))
  }

  const updateExtras = <K extends keyof QuoteData['extras']>(field: K, value: QuoteData['extras'][K]) => {
    onChange((prev) => ({
      ...prev,
      extras: { ...prev.extras, [field]: value },
    }))
  }

  const updateItem = (id: string, patch: Partial<QuoteItem>) => {
    onChange((prev) => ({
      ...prev,
      items: prev.items.map((item) => (item.id === id ? { ...item, ...patch } : item)),
    }))
  }

  const addItem = () => {
    onChange((prev) => ({
      ...prev,
      items: [...prev.items, createEmptyItem('mano_obra')],
    }))
  }

  const removeItem = (id: string) => {
    onChange((prev) => {
      if (prev.items.length <= 1) {
        return { ...prev, items: [createEmptyItem('mano_obra')] }
      }
      return { ...prev, items: prev.items.filter((i) => i.id !== id) }
    })
  }

  return (
    <div className="space-y-6">
      {/* 1. Template Selector */}
      <section className="rounded-2xl border border-slate-200 bg-white p-4 sm:p-5 shadow-xs">
        <TemplateSelector
          value={quote.templateId}
          onChange={(templateId) => onChange((prev) => ({ ...prev, templateId }))}
        />
      </section>

      {/* 2. Folio, Date, Validity, IVA */}
      <section className="rounded-2xl border border-slate-200 bg-white p-4 sm:p-5 shadow-xs space-y-4">
        <h2 className="text-sm font-semibold text-slate-800">Datos de la cotización</h2>
        <div className="grid grid-cols-2 sm:grid-cols-3 gap-3">
          <div>
            <label htmlFor={`${baseId}-folio`} className="block text-xs font-medium text-slate-600 mb-1">
              N° Folio
            </label>
            <input
              id={`${baseId}-folio`}
              type="text"
              value={quote.folio}
              onChange={(e) => onChange((p) => ({ ...p, folio: e.target.value }))}
              className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm font-semibold text-slate-900"
            />
          </div>
          <div>
            <label htmlFor={`${baseId}-fecha`} className="block text-xs font-medium text-slate-600 mb-1">
              Fecha emisión
            </label>
            <input
              id={`${baseId}-fecha`}
              type="date"
              value={quote.fecha}
              onChange={(e) => onChange((p) => ({ ...p, fecha: e.target.value }))}
              className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900"
            />
          </div>
          <div className="col-span-2 sm:col-span-1">
            <label htmlFor={`${baseId}-validez`} className="block text-xs font-medium text-slate-600 mb-1">
              Validez
            </label>
            <input
              id={`${baseId}-validez`}
              type="text"
              list={`${baseId}-validez-list`}
              value={quote.validez}
              onChange={(e) => onChange((p) => ({ ...p, validez: e.target.value }))}
              placeholder="15 días"
              className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900"
            />
            <datalist id={`${baseId}-validez-list`}>
              {VALIDITY_OPTIONS.map((opt) => (
                <option key={opt} value={opt} />
              ))}
            </datalist>
          </div>
        </div>

        {/* IVA 19% Toggle */}
        <div className="flex items-center justify-between rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2.5">
          <div>
            <label htmlFor={`${baseId}-iva`} className="text-sm font-medium text-slate-800 cursor-pointer">
              Incluir IVA (19%)
            </label>
            <p className="text-xs text-slate-500">
              {quote.incluirIva ? 'Suma 19% al subtotal neto' : 'Cotización exenta / valor directo'}
            </p>
          </div>
          <input
            id={`${baseId}-iva`}
            type="checkbox"
            checked={quote.incluirIva}
            onChange={(e) => onChange((p) => ({ ...p, incluirIva: e.target.checked }))}
            className="h-5 w-5 rounded border-slate-300 accent-blue-600 cursor-pointer"
          />
        </div>
      </section>

      {/* 3. Client Details */}
      <section className="rounded-2xl border border-slate-200 bg-white p-4 sm:p-5 shadow-xs space-y-3.5">
        <h2 className="text-sm font-semibold text-slate-800">Datos del cliente</h2>
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
          <div>
            <label htmlFor={`${baseId}-cl-nombre`} className="block text-xs font-medium text-slate-600 mb-1">
              Nombre o Razón Social
            </label>
            <input
              id={`${baseId}-cl-nombre`}
              type="text"
              autoComplete="name"
              placeholder="Ej: Constructora Andes Ltda."
              value={quote.client.nombre}
              onChange={(e) => updateClient('nombre', e.target.value)}
              className="w-full min-h-[44px] rounded-xl border border-slate-300 px-3 py-2 text-sm"
            />
          </div>
          <div>
            <label htmlFor={`${baseId}-cl-rut`} className="block text-xs font-medium text-slate-600 mb-1">
              RUT (opcional)
            </label>
            <input
              id={`${baseId}-cl-rut`}
              type="text"
              placeholder="77.987.654-3"
              value={quote.client.rut}
              onChange={(e) => updateClient('rut', e.target.value)}
              className="w-full min-h-[44px] rounded-xl border border-slate-300 px-3 py-2 text-sm"
            />
          </div>
          <div>
            <label htmlFor={`${baseId}-cl-contacto`} className="block text-xs font-medium text-slate-600 mb-1">
              Atención / Contacto
            </label>
            <input
              id={`${baseId}-cl-contacto`}
              type="text"
              placeholder="Nombre de quien solicita"
              value={quote.client.contacto}
              onChange={(e) => updateClient('contacto', e.target.value)}
              className="w-full min-h-[44px] rounded-xl border border-slate-300 px-3 py-2 text-sm"
            />
          </div>
          <div>
            <label htmlFor={`${baseId}-cl-tel`} className="block text-xs font-medium text-slate-600 mb-1">
              Teléfono / WhatsApp
            </label>
            <input
              id={`${baseId}-cl-tel`}
              type="tel"
              autoComplete="tel"
              placeholder="+56 9 8765 4321"
              value={quote.client.telefono}
              onChange={(e) => updateClient('telefono', e.target.value)}
              className="w-full min-h-[44px] rounded-xl border border-slate-300 px-3 py-2 text-sm"
            />
          </div>
          <div>
            <label htmlFor={`${baseId}-cl-correo`} className="block text-xs font-medium text-slate-600 mb-1">
              Correo electrónico
            </label>
            <input
              id={`${baseId}-cl-correo`}
              type="email"
              autoComplete="email"
              placeholder="cliente@empresa.cl"
              value={quote.client.correo}
              onChange={(e) => updateClient('correo', e.target.value)}
              className="w-full min-h-[44px] rounded-xl border border-slate-300 px-3 py-2 text-sm"
            />
          </div>
          <div>
            <label htmlFor={`${baseId}-cl-dir`} className="block text-xs font-medium text-slate-600 mb-1">
              Dirección (opcional)
            </label>
            <input
              id={`${baseId}-cl-dir`}
              type="text"
              autoComplete="street-address"
              placeholder="Comuna, ciudad"
              value={quote.client.direccion}
              onChange={(e) => updateClient('direccion', e.target.value)}
              className="w-full min-h-[44px] rounded-xl border border-slate-300 px-3 py-2 text-sm"
            />
          </div>
        </div>
      </section>

      {/* 4. Template-Specific Fields */}
      {quote.templateId === 'tecnico' && (
        <section className="rounded-2xl border border-amber-200 bg-amber-50/50 p-4 sm:p-5 space-y-3">
          <h2 className="text-sm font-semibold text-amber-950">Detalles de Servicio Técnico</h2>
          <div className="grid grid-cols-1 gap-3">
            <div>
              <label htmlFor={`${baseId}-garantia`} className="block text-xs font-medium text-amber-900 mb-1">
                Garantía del servicio
              </label>
              <input
                id={`${baseId}-garantia`}
                type="text"
                value={quote.extras.garantia}
                onChange={(e) => updateExtras('garantia', e.target.value)}
                placeholder="Ej: 90 días por mano de obra"
                className="w-full min-h-[44px] rounded-xl border border-amber-300 bg-white px-3 py-2 text-sm"
              />
            </div>
            <div>
              <label htmlFor={`${baseId}-obstec`} className="block text-xs font-medium text-amber-900 mb-1">
                Diagnóstico / Observaciones técnicas
              </label>
              <textarea
                id={`${baseId}-obstec`}
                rows={2}
                value={quote.extras.observacionesTecnicas}
                onChange={(e) => updateExtras('observacionesTecnicas', e.target.value)}
                placeholder="Detalle técnico, modelo de equipo o condiciones de revisión..."
                className="w-full rounded-xl border border-amber-300 bg-white px-3 py-2 text-sm"
              />
            </div>
          </div>
        </section>
      )}

      {quote.templateId === 'industrial' && (
        <section className="rounded-2xl border border-slate-300 bg-slate-100/70 p-4 sm:p-5 space-y-3">
          <h2 className="text-sm font-semibold text-slate-900">Condiciones Industriales / Obra</h2>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div>
              <label htmlFor={`${baseId}-oc`} className="block text-xs font-medium text-slate-700 mb-1">
                N° Orden de Compra
              </label>
              <input
                id={`${baseId}-oc`}
                type="text"
                value={quote.extras.ordenCompra}
                onChange={(e) => updateExtras('ordenCompra', e.target.value)}
                placeholder="Ej: OC-4502 / Por emitir"
                className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm"
              />
            </div>
            <div>
              <label htmlFor={`${baseId}-plazo`} className="block text-xs font-medium text-slate-700 mb-1">
                Plazo de entrega / ejecución
              </label>
              <input
                id={`${baseId}-plazo`}
                type="text"
                value={quote.extras.plazo}
                onChange={(e) => updateExtras('plazo', e.target.value)}
                placeholder="Ej: 5 días hábiles"
                className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm"
              />
            </div>
            <div>
              <label htmlFor={`${baseId}-pago`} className="block text-xs font-medium text-slate-700 mb-1">
                Condiciones de pago
              </label>
              <input
                id={`${baseId}-pago`}
                type="text"
                value={quote.extras.condicionesPago}
                onChange={(e) => updateExtras('condicionesPago', e.target.value)}
                placeholder="50% anticipo / 50% entrega"
                className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm"
              />
            </div>
            <div>
              <label htmlFor={`${baseId}-lugar`} className="block text-xs font-medium text-slate-700 mb-1">
                Lugar / Faena
              </label>
              <input
                id={`${baseId}-lugar`}
                type="text"
                value={quote.extras.lugar}
                onChange={(e) => updateExtras('lugar', e.target.value)}
                placeholder="Planta / Obra / Taller"
                className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm"
              />
            </div>
          </div>
        </section>
      )}

      {quote.templateId === 'eventos' && (
        <section className="rounded-2xl border border-stone-300 bg-stone-100/70 p-4 sm:p-5 space-y-3">
          <h2 className="text-sm font-semibold text-stone-900">Detalles del Evento / Pack</h2>
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            <div>
              <label htmlFor={`${baseId}-ev-fecha`} className="block text-xs font-medium text-stone-700 mb-1">
                Fecha del evento
              </label>
              <input
                id={`${baseId}-ev-fecha`}
                type="date"
                value={quote.extras.fechaEvento}
                onChange={(e) => updateExtras('fechaEvento', e.target.value)}
                className="w-full min-h-[44px] rounded-xl border border-stone-300 bg-white px-3 py-2 text-sm"
              />
            </div>
            <div>
              <label htmlFor={`${baseId}-ev-pers`} className="block text-xs font-medium text-stone-700 mb-1">
                N° Personas
              </label>
              <input
                id={`${baseId}-ev-pers`}
                type="text"
                inputMode="numeric"
                placeholder="Ej: 80 invitados"
                value={quote.extras.numeroPersonas}
                onChange={(e) => updateExtras('numeroPersonas', e.target.value)}
                className="w-full min-h-[44px] rounded-xl border border-stone-300 bg-white px-3 py-2 text-sm"
              />
            </div>
            <div>
              <label htmlFor={`${baseId}-ev-abono`} className="block text-xs font-medium text-stone-700 mb-1">
                % Abono reserva
              </label>
              <input
                id={`${baseId}-ev-abono`}
                type="number"
                min={0}
                max={100}
                inputMode="numeric"
                value={quote.extras.porcentajeAbono}
                onChange={(e) => updateExtras('porcentajeAbono', Math.min(100, Math.max(0, Number(e.target.value) || 0)))}
                className="w-full min-h-[44px] rounded-xl border border-stone-300 bg-white px-3 py-2 text-sm"
              />
            </div>
          </div>
        </section>
      )}

      {/* 5. Dynamic Items */}
      <section className="rounded-2xl border border-slate-200 bg-white p-4 sm:p-5 shadow-xs space-y-4">
        <div className="flex items-center justify-between">
          <h2 className="text-sm font-semibold text-slate-800">Ítems / Servicios ({quote.items.length})</h2>
          <button
            type="button"
            onClick={addItem}
            className="inline-flex min-h-[40px] items-center gap-1.5 rounded-xl bg-slate-900 px-3.5 text-xs font-semibold text-white hover:bg-slate-800"
          >
            <Plus className="h-4 w-4" />
            Agregar ítem
          </button>
        </div>

        <datalist id={`${baseId}-unidades`}>
          <option value="un" />
          <option value="hrs" />
          <option value="gl" />
          <option value="m²" />
          <option value="kg" />
          <option value="pack" />
          <option value="servicio" />
        </datalist>

        <div className="space-y-3">
          {quote.items.map((item, idx) => (
            <div key={item.id} className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-3">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-bold uppercase tracking-wider text-slate-500">Ítem #{idx + 1}</span>
                <div className="flex items-center gap-2">
                  <span className="text-xs font-bold text-slate-800">{formatCLP(calculateItemTotal(item))}</span>
                  <button
                    type="button"
                    onClick={() => removeItem(item.id)}
                    aria-label={`Eliminar ítem ${idx + 1}`}
                    className="flex h-9 w-9 items-center justify-center rounded-lg text-slate-400 hover:bg-red-50 hover:text-red-600"
                  >
                    <Trash2 className="h-4 w-4" />
                  </button>
                </div>
              </div>

              {quote.templateId === 'tecnico' && (
                <div>
                  <label htmlFor={`${baseId}-cat-${item.id}`} className="block text-xs font-medium text-slate-600 mb-1">
                    Tipo de ítem
                  </label>
                  <select
                    id={`${baseId}-cat-${item.id}`}
                    value={item.categoria}
                    onChange={(e) =>
                      updateItem(item.id, { categoria: e.target.value === 'repuestos' ? 'repuestos' : 'mano_obra' })
                    }
                    className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm"
                  >
                    <option value="mano_obra">Mano de Obra / Servicio Técnico</option>
                    <option value="repuestos">Repuestos / Materiales</option>
                  </select>
                </div>
              )}

              <div>
                <label htmlFor={`${baseId}-desc-${item.id}`} className="block text-xs font-medium text-slate-600 mb-1">
                  Descripción
                </label>
                <input
                  id={`${baseId}-desc-${item.id}`}
                  type="text"
                  placeholder="Ej: Mantención preventiva equipo aire acondicionado"
                  value={item.descripcion}
                  onChange={(e) => updateItem(item.id, { descripcion: e.target.value })}
                  className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm"
                />
              </div>

              <div className="grid grid-cols-3 gap-2.5">
                <div>
                  <label htmlFor={`${baseId}-cant-${item.id}`} className="block text-xs font-medium text-slate-600 mb-1">
                    Cantidad
                  </label>
                  <input
                    id={`${baseId}-cant-${item.id}`}
                    type="number"
                    min={0}
                    step="any"
                    inputMode="decimal"
                    value={item.cantidad}
                    onChange={(e) => updateItem(item.id, { cantidad: Math.max(0, Number(e.target.value) || 0) })}
                    className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm"
                  />
                </div>
                <div>
                  <label htmlFor={`${baseId}-unid-${item.id}`} className="block text-xs font-medium text-slate-600 mb-1">
                    Unidad
                  </label>
                  <input
                    id={`${baseId}-unid-${item.id}`}
                    type="text"
                    list={`${baseId}-unidades`}
                    placeholder="un"
                    value={item.unidad}
                    onChange={(e) => updateItem(item.id, { unidad: e.target.value })}
                    className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm"
                  />
                </div>
                <div>
                  <label htmlFor={`${baseId}-val-${item.id}`} className="block text-xs font-medium text-slate-600 mb-1">
                    V. Unitario ($)
                  </label>
                  <input
                    id={`${baseId}-val-${item.id}`}
                    type="number"
                    min={0}
                    step="1"
                    inputMode="numeric"
                    value={item.valorUnitario || ''}
                    placeholder="0"
                    onChange={(e) => updateItem(item.id, { valorUnitario: Math.max(0, Number(e.target.value) || 0) })}
                    className="w-full min-h-[44px] rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm"
                  />
                </div>
              </div>
            </div>
          ))}
        </div>

        <button
          type="button"
          onClick={addItem}
          className="flex w-full min-h-[48px] items-center justify-center gap-2 rounded-xl border-2 border-dashed border-slate-300 bg-slate-50/50 text-sm font-semibold text-slate-700 hover:border-slate-400 hover:bg-slate-100"
        >
          <Plus className="h-4 w-4" />
          Agregar otro ítem
        </button>

        {/* Quick Totals Summary */}
        <div className="rounded-xl bg-slate-900 p-4 text-white space-y-1.5">
          <div className="flex justify-between text-xs text-slate-300">
            <span>Subtotal Neto</span>
            <span>{formatCLP(totals.neto)}</span>
          </div>
          {quote.incluirIva && (
            <div className="flex justify-between text-xs text-slate-300">
              <span>IVA (19%)</span>
              <span>{formatCLP(totals.iva)}</span>
            </div>
          )}
          <div className="flex justify-between text-base font-bold pt-1 border-t border-slate-700">
            <span>Total</span>
            <span className="text-emerald-400">{formatCLP(totals.total)}</span>
          </div>
        </div>
      </section>

      {/* 6. Observations */}
      <section className="rounded-2xl border border-slate-200 bg-white p-4 sm:p-5 shadow-xs space-y-2">
        <label htmlFor={`${baseId}-obs`} className="block text-sm font-semibold text-slate-800">
          Observaciones generales (opcional)
        </label>
        <textarea
          id={`${baseId}-obs`}
          rows={3}
          value={quote.observaciones}
          onChange={(e) => onChange((p) => ({ ...p, observaciones: e.target.value }))}
          placeholder="Condiciones de entrega, forma de pago, notas adicionales..."
          className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm"
        />
      </section>
    </div>
  )
}
