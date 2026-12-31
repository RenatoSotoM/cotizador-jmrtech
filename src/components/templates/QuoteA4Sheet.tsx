import type { CSSProperties } from 'react'
import type { BusinessConfig, QuoteData, QuoteItem, QuoteTotals } from '../../types/quote'
import { calculateItemTotal, calculateTotals, formatCLP, formatDateCL } from '../../utils/formatters'
import { formatBankLine, getDisplayBusinessName, getDisplayClientName, hasBankDetails } from './shared'

interface QuoteA4SheetProps {
  quote: QuoteData
  business: BusinessConfig
  sheetId?: string
}

const A4_BASE_STYLE: CSSProperties = {
  width: '794px',
  minHeight: '1123px',
  boxSizing: 'border-box',
  fontFamily: "system-ui, -apple-system, 'Segoe UI', Roboto, Arial, sans-serif",
  color: '#0f172a',
  backgroundColor: '#ffffff',
  display: 'flex',
  flexDirection: 'column',
  position: 'relative',
}

export function QuoteA4Sheet({ quote, business, sheetId }: QuoteA4SheetProps) {
  const totals = calculateTotals(quote.items, quote.incluirIva)

  switch (quote.templateId) {
    case 'minimalista':
      return <MinimalistaTemplate quote={quote} business={business} totals={totals} sheetId={sheetId} />
    case 'tecnico':
      return <TecnicoTemplate quote={quote} business={business} totals={totals} sheetId={sheetId} />
    case 'industrial':
      return <IndustrialTemplate quote={quote} business={business} totals={totals} sheetId={sheetId} />
    case 'eventos':
      return <EventosTemplate quote={quote} business={business} totals={totals} sheetId={sheetId} />
    case 'clasica':
    default:
      return <ClasicaTemplate quote={quote} business={business} totals={totals} sheetId={sheetId} />
  }
}

interface TemplateProps {
  quote: QuoteData
  business: BusinessConfig
  totals: QuoteTotals
  sheetId?: string
}

/* ============================================================================
 * 1. CLÁSICA CORPORATIVA — Cabecera azul marino (#1e3a8a), grilla empresa/cliente,
 *    tabla formal, resumen e info bancaria al pie.
 * ============================================================================ */
function ClasicaTemplate({ quote, business, totals, sheetId }: TemplateProps) {
  const navy = '#1e3a8a'
  const accent = business.accentColor || navy

  return (
    <div id={sheetId} style={{ ...A4_BASE_STYLE, backgroundColor: '#ffffff' }}>
      {/* Header */}
      <div
        style={{
          backgroundColor: navy,
          color: '#ffffff',
          padding: '32px 44px',
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          borderBottom: `4px solid ${accent === navy ? '#3b82f6' : accent}`,
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: '18px' }}>
          {business.logoBase64 && (
            <img
              src={business.logoBase64}
              alt="Logo"
              style={{
                maxWidth: '76px',
                maxHeight: '76px',
                objectFit: 'contain',
                backgroundColor: '#ffffff',
                borderRadius: '8px',
                padding: '6px',
              }}
            />
          )}
          <div>
            <div style={{ fontSize: '22px', fontWeight: 700, letterSpacing: '-0.01em' }}>
              {getDisplayBusinessName(business)}
            </div>
            {business.giro && (
              <div style={{ fontSize: '12px', color: '#dbeafe', marginTop: '2px' }}>{business.giro}</div>
            )}
            <div style={{ fontSize: '11.5px', color: '#bfdbfe', marginTop: '4px' }}>
              {[business.rut ? `RUT: ${business.rut}` : '', business.telefono, business.correo]
                .filter(Boolean)
                .join(' · ')}
            </div>
            {business.direccion && (
              <div style={{ fontSize: '11px', color: '#bfdbfe', marginTop: '2px' }}>{business.direccion}</div>
            )}
          </div>
        </div>

        <div style={{ textAlign: 'right' }}>
          <div style={{ fontSize: '11px', letterSpacing: '0.14em', textTransform: 'uppercase', color: '#93c5fd' }}>
            Cotización
          </div>
          <div style={{ fontSize: '28px', fontWeight: 800, lineHeight: 1.1, marginTop: '2px' }}>
            N° {quote.folio}
          </div>
          <div style={{ fontSize: '12px', color: '#dbeafe', marginTop: '6px' }}>
            Fecha: {formatDateCL(quote.fecha)}
          </div>
          <div style={{ fontSize: '12px', color: '#dbeafe' }}>Validez: {quote.validez || '15 días'}</div>
        </div>
      </div>

      {/* Body */}
      <div style={{ padding: '32px 44px', flex: 1, display: 'flex', flexDirection: 'column', gap: '24px' }}>
        {/* Client / Business Grid */}
        <div
          style={{
            display: 'grid',
            gridTemplateColumns: '1fr 1fr',
            gap: '16px',
            backgroundColor: '#f8fafc',
            border: '1px solid #e2e8f0',
            borderRadius: '8px',
            padding: '16px 20px',
          }}
        >
          <div>
            <div
              style={{
                fontSize: '10.5px',
                fontWeight: 700,
                textTransform: 'uppercase',
                letterSpacing: '0.08em',
                color: navy,
                marginBottom: '6px',
              }}
            >
              Cliente
            </div>
            <div style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a' }}>
              {getDisplayClientName(quote.client)}
            </div>
            {quote.client.rut && (
              <div style={{ fontSize: '12px', color: '#475569', marginTop: '2px' }}>RUT: {quote.client.rut}</div>
            )}
            {quote.client.direccion && (
              <div style={{ fontSize: '12px', color: '#475569', marginTop: '2px' }}>{quote.client.direccion}</div>
            )}
          </div>
          <div>
            <div
              style={{
                fontSize: '10.5px',
                fontWeight: 700,
                textTransform: 'uppercase',
                letterSpacing: '0.08em',
                color: navy,
                marginBottom: '6px',
              }}
            >
              Contacto
            </div>
            <div style={{ fontSize: '12.5px', color: '#334155' }}>
              Atención: {quote.client.contacto || '—'}
            </div>
            <div style={{ fontSize: '12.5px', color: '#334155', marginTop: '2px' }}>
              Teléfono: {quote.client.telefono || '—'}
            </div>
            <div style={{ fontSize: '12.5px', color: '#334155', marginTop: '2px' }}>
              Correo: {quote.client.correo || '—'}
            </div>
          </div>
        </div>

        {/* Table */}
        <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12.5px' }}>
          <thead>
            <tr style={{ backgroundColor: '#eff6ff', borderBottom: `2px solid ${navy}`, color: navy }}>
              <th style={{ textAlign: 'left', padding: '10px 12px', fontWeight: 700 }}>Descripción</th>
              <th style={{ textAlign: 'center', padding: '10px 8px', fontWeight: 700, width: '70px' }}>Cant.</th>
              <th style={{ textAlign: 'center', padding: '10px 8px', fontWeight: 700, width: '70px' }}>Unidad</th>
              <th style={{ textAlign: 'right', padding: '10px 12px', fontWeight: 700, width: '115px' }}>
                V. Unitario
              </th>
              <th style={{ textAlign: 'right', padding: '10px 12px', fontWeight: 700, width: '120px' }}>Subtotal</th>
            </tr>
          </thead>
          <tbody>
            {quote.items.map((item, idx) => (
              <tr
                key={item.id}
                style={{
                  borderBottom: '1px solid #e2e8f0',
                  backgroundColor: idx % 2 === 1 ? '#f8fafc' : '#ffffff',
                }}
              >
                <td style={{ padding: '10px 12px', color: '#0f172a' }}>
                  {item.descripcion || <span style={{ color: '#94a3b8' }}>Ítem sin descripción</span>}
                </td>
                <td style={{ padding: '10px 8px', textAlign: 'center', color: '#334155' }}>{item.cantidad}</td>
                <td style={{ padding: '10px 8px', textAlign: 'center', color: '#64748b' }}>
                  {item.unidad || 'un'}
                </td>
                <td style={{ padding: '10px 12px', textAlign: 'right', color: '#334155' }}>
                  {formatCLP(item.valorUnitario)}
                </td>
                <td style={{ padding: '10px 12px', textAlign: 'right', fontWeight: 600, color: '#0f172a' }}>
                  {formatCLP(calculateItemTotal(item))}
                </td>
              </tr>
            ))}
          </tbody>
        </table>

        {/* Totals + Observations */}
        <div style={{ display: 'flex', justifyContent: 'space-between', gap: '24px', marginTop: '4px' }}>
          <div style={{ flex: 1 }}>
            {quote.observaciones.trim() && (
              <div
                style={{
                  backgroundColor: '#f8fafc',
                  borderLeft: `3px solid ${navy}`,
                  padding: '12px 14px',
                  borderRadius: '0 6px 6px 0',
                }}
              >
                <div style={{ fontSize: '11px', fontWeight: 700, color: navy, textTransform: 'uppercase' }}>
                  Observaciones
                </div>
                <div style={{ fontSize: '12px', color: '#334155', marginTop: '4px', whiteSpace: 'pre-line' }}>
                  {quote.observaciones}
                </div>
              </div>
            )}
          </div>

          <div
            style={{
              width: '260px',
              border: '1px solid #cbd5e1',
              borderRadius: '8px',
              overflow: 'hidden',
            }}
          >
            <div
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                padding: '9px 14px',
                fontSize: '12.5px',
                borderBottom: '1px solid #e2e8f0',
              }}
            >
              <span style={{ color: '#475569' }}>Subtotal Neto</span>
              <span style={{ fontWeight: 600 }}>{formatCLP(totals.neto)}</span>
            </div>
            {quote.incluirIva && (
              <div
                style={{
                  display: 'flex',
                  justifyContent: 'space-between',
                  padding: '9px 14px',
                  fontSize: '12.5px',
                  borderBottom: '1px solid #e2e8f0',
                }}
              >
                <span style={{ color: '#475569' }}>IVA (19%)</span>
                <span style={{ fontWeight: 600 }}>{formatCLP(totals.iva)}</span>
              </div>
            )}
            <div
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                padding: '12px 14px',
                fontSize: '15px',
                fontWeight: 800,
                backgroundColor: navy,
                color: '#ffffff',
              }}
            >
              <span>TOTAL</span>
              <span>{formatCLP(totals.total)}</span>
            </div>
          </div>
        </div>
      </div>

      {/* Footer */}
      <div
        style={{
          marginTop: 'auto',
          padding: '18px 44px 26px',
          borderTop: '1px solid #e2e8f0',
          backgroundColor: '#f8fafc',
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          fontSize: '11.5px',
          color: '#475569',
        }}
      >
        <div>
          {hasBankDetails(business) ? (
            <>
              <strong style={{ color: navy }}>Datos para transferencia:</strong> {formatBankLine(business)}
              {business.rut ? ` · RUT ${business.rut}` : ''}
            </>
          ) : (
            <span>Gracias por su preferencia.</span>
          )}
        </div>
        <div style={{ color: '#64748b', fontSize: '10.5px' }}>Documento válido por {quote.validez || '15 días'}</div>
      </div>
    </div>
  )
}

/* ============================================================================
 * 2. MINIMALISTA EMPRENDEDOR — Blanco puro, mucho aire, acento carbón (#18181b),
 *    lista limpia pensada para leer en celular/WhatsApp.
 * ============================================================================ */
function MinimalistaTemplate({ quote, business, totals, sheetId }: TemplateProps) {
  const charcoal = '#18181b'

  return (
    <div id={sheetId} style={{ ...A4_BASE_STYLE, backgroundColor: '#ffffff', padding: '48px 52px', color: charcoal }}>
      {/* Top Bar */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '36px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '16px' }}>
          {business.logoBase64 && (
            <img
              src={business.logoBase64}
              alt="Logo"
              style={{ maxWidth: '64px', maxHeight: '64px', objectFit: 'contain', borderRadius: '6px' }}
            />
          )}
          <div>
            <div style={{ fontSize: '20px', fontWeight: 700, letterSpacing: '-0.02em', color: charcoal }}>
              {getDisplayBusinessName(business)}
            </div>
            <div style={{ fontSize: '12px', color: '#71717a', marginTop: '3px' }}>
              {[business.telefono, business.correo].filter(Boolean).join(' · ') || business.giro}
            </div>
            {business.rut && <div style={{ fontSize: '11.5px', color: '#a1a1aa' }}>RUT {business.rut}</div>}
          </div>
        </div>

        <div style={{ textAlign: 'right' }}>
          <div
            style={{
              display: 'inline-block',
              backgroundColor: charcoal,
              color: '#ffffff',
              fontSize: '11px',
              fontWeight: 600,
              letterSpacing: '0.08em',
              padding: '4px 10px',
              borderRadius: '999px',
              textTransform: 'uppercase',
            }}
          >
            Cotización #{quote.folio}
          </div>
          <div style={{ fontSize: '12.5px', color: '#52525b', marginTop: '8px' }}>{formatDateCL(quote.fecha)}</div>
          <div style={{ fontSize: '11.5px', color: '#a1a1aa' }}>Válida por {quote.validez || '15 días'}</div>
        </div>
      </div>

      {/* Client Strip */}
      <div
        style={{
          borderTop: '1px solid #e4e4e7',
          borderBottom: '1px solid #e4e4e7',
          padding: '16px 0',
          marginBottom: '28px',
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
        }}
      >
        <div>
          <div style={{ fontSize: '11px', textTransform: 'uppercase', letterSpacing: '0.08em', color: '#a1a1aa' }}>
            Preparado para
          </div>
          <div style={{ fontSize: '16px', fontWeight: 600, color: charcoal, marginTop: '2px' }}>
            {getDisplayClientName(quote.client)}
          </div>
          {(quote.client.contacto || quote.client.rut) && (
            <div style={{ fontSize: '12px', color: '#71717a', marginTop: '2px' }}>
              {[quote.client.contacto, quote.client.rut ? `RUT ${quote.client.rut}` : ''].filter(Boolean).join(' · ')}
            </div>
          )}
        </div>
        <div style={{ textAlign: 'right', fontSize: '12px', color: '#52525b' }}>
          {quote.client.telefono && <div>{quote.client.telefono}</div>}
          {quote.client.correo && <div>{quote.client.correo}</div>}
        </div>
      </div>

      {/* Clean List */}
      <div style={{ flex: 1 }}>
        <div
          style={{
            display: 'grid',
            gridTemplateColumns: '1fr 90px 110px 115px',
            fontSize: '11px',
            fontWeight: 600,
            textTransform: 'uppercase',
            letterSpacing: '0.06em',
            color: '#a1a1aa',
            paddingBottom: '10px',
            borderBottom: `2px solid ${charcoal}`,
          }}
        >
          <div>Detalle</div>
          <div style={{ textAlign: 'center' }}>Cant.</div>
          <div style={{ textAlign: 'right' }}>Unitario</div>
          <div style={{ textAlign: 'right' }}>Total</div>
        </div>

        {quote.items.map((item) => (
          <div
            key={item.id}
            style={{
              display: 'grid',
              gridTemplateColumns: '1fr 90px 110px 115px',
              alignItems: 'center',
              padding: '14px 0',
              borderBottom: '1px solid #f4f4f5',
              fontSize: '13px',
            }}
          >
            <div style={{ fontWeight: 500, color: charcoal, paddingRight: '12px' }}>
              {item.descripcion || <span style={{ color: '#a1a1aa' }}>Ítem sin descripción</span>}
            </div>
            <div style={{ textAlign: 'center', color: '#52525b' }}>
              {item.cantidad} {item.unidad || 'un'}
            </div>
            <div style={{ textAlign: 'right', color: '#71717a' }}>{formatCLP(item.valorUnitario)}</div>
            <div style={{ textAlign: 'right', fontWeight: 600, color: charcoal }}>
              {formatCLP(calculateItemTotal(item))}
            </div>
          </div>
        ))}
      </div>

      {/* Summary */}
      <div style={{ marginTop: '28px', display: 'flex', justifyContent: 'space-between', alignItems: 'flex-end', gap: '32px' }}>
        <div style={{ flex: 1 }}>
          {quote.observaciones.trim() && (
            <div style={{ fontSize: '12px', color: '#52525b', lineHeight: 1.5 }}>
              <strong style={{ color: charcoal }}>Notas:</strong> {quote.observaciones}
            </div>
          )}
          {hasBankDetails(business) && (
            <div style={{ marginTop: '12px', fontSize: '12px', color: '#52525b' }}>
              <strong style={{ color: charcoal }}>Transferencia:</strong> {formatBankLine(business)}
            </div>
          )}
        </div>

        <div style={{ width: '240px', borderTop: `2px solid ${charcoal}`, paddingTop: '12px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12.5px', color: '#52525b', marginBottom: '6px' }}>
            <span>Neto</span>
            <span>{formatCLP(totals.neto)}</span>
          </div>
          {quote.incluirIva && (
            <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12.5px', color: '#52525b', marginBottom: '8px' }}>
              <span>IVA (19%)</span>
              <span>{formatCLP(totals.iva)}</span>
            </div>
          )}
          <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '20px', fontWeight: 800, color: charcoal }}>
            <span>Total</span>
            <span>{formatCLP(totals.total)}</span>
          </div>
        </div>
      </div>
    </div>
  )
}

/* ============================================================================
 * 3. SERVICIOS TÉCNICOS / MANTENCIÓN — Cabecera gris grafito (#334155) + acento
 *    ámbar (#d97706), separando Mano de Obra, Repuestos/Materiales, Obs y Garantía.
 * ============================================================================ */
function TecnicoTemplate({ quote, business, totals, sheetId }: TemplateProps) {
  const graphite = '#334155'
  const amber = '#d97706'
  const laborItems = quote.items.filter((i) => i.categoria !== 'repuestos')
  const partItems = quote.items.filter((i) => i.categoria === 'repuestos')

  const renderSection = (title: string, items: QuoteItem[], badgeBg: string, badgeText: string) => (
    <div style={{ marginBottom: '16px' }}>
      <div
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          backgroundColor: badgeBg,
          color: badgeText,
          padding: '7px 12px',
          borderRadius: '6px 6px 0 0',
          fontSize: '11.5px',
          fontWeight: 700,
          textTransform: 'uppercase',
          letterSpacing: '0.06em',
        }}
      >
        <span>{title}</span>
        <span>{items.length} ítem(s)</span>
      </div>
      <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px', border: '1px solid #cbd5e1' }}>
        <thead>
          <tr style={{ backgroundColor: '#f8fafc', borderBottom: '1px solid #cbd5e1', color: '#475569' }}>
            <th style={{ textAlign: 'left', padding: '8px 10px' }}>Descripción</th>
            <th style={{ textAlign: 'center', padding: '8px 6px', width: '65px' }}>Cant.</th>
            <th style={{ textAlign: 'center', padding: '8px 6px', width: '65px' }}>Unid.</th>
            <th style={{ textAlign: 'right', padding: '8px 10px', width: '105px' }}>Unitario</th>
            <th style={{ textAlign: 'right', padding: '8px 10px', width: '110px' }}>Subtotal</th>
          </tr>
        </thead>
        <tbody>
          {items.length === 0 ? (
            <tr>
              <td colSpan={5} style={{ padding: '10px', textAlign: 'center', color: '#94a3b8', fontStyle: 'italic' }}>
                Sin ítems en esta sección
              </td>
            </tr>
          ) : (
            items.map((item) => (
              <tr key={item.id} style={{ borderBottom: '1px solid #e2e8f0' }}>
                <td style={{ padding: '8px 10px', color: '#0f172a' }}>
                  {item.descripcion || <span style={{ color: '#94a3b8' }}>Sin descripción</span>}
                </td>
                <td style={{ padding: '8px 6px', textAlign: 'center' }}>{item.cantidad}</td>
                <td style={{ padding: '8px 6px', textAlign: 'center', color: '#64748b' }}>{item.unidad || 'un'}</td>
                <td style={{ padding: '8px 10px', textAlign: 'right' }}>{formatCLP(item.valorUnitario)}</td>
                <td style={{ padding: '8px 10px', textAlign: 'right', fontWeight: 600 }}>
                  {formatCLP(calculateItemTotal(item))}
                </td>
              </tr>
            ))
          )}
        </tbody>
      </table>
    </div>
  )

  return (
    <div id={sheetId} style={{ ...A4_BASE_STYLE, backgroundColor: '#ffffff' }}>
      {/* Header */}
      <div
        style={{
          backgroundColor: graphite,
          color: '#ffffff',
          padding: '28px 40px',
          borderBottom: `5px solid ${amber}`,
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: '16px' }}>
          {business.logoBase64 && (
            <img
              src={business.logoBase64}
              alt="Logo"
              style={{
                maxWidth: '68px',
                maxHeight: '68px',
                objectFit: 'contain',
                backgroundColor: '#ffffff',
                borderRadius: '6px',
                padding: '4px',
              }}
            />
          )}
          <div>
            <div style={{ fontSize: '21px', fontWeight: 700 }}>{getDisplayBusinessName(business)}</div>
            <div style={{ fontSize: '12px', color: '#cbd5e1', marginTop: '2px' }}>
              {business.giro || 'Servicios Técnicos y Mantención'}
            </div>
            <div style={{ fontSize: '11.5px', color: '#94a3b8', marginTop: '3px' }}>
              {[business.rut ? `RUT ${business.rut}` : '', business.telefono, business.correo].filter(Boolean).join(' · ')}
            </div>
          </div>
        </div>
        <div style={{ textAlign: 'right' }}>
          <div
            style={{
              backgroundColor: amber,
              color: '#ffffff',
              fontSize: '11px',
              fontWeight: 700,
              padding: '4px 10px',
              borderRadius: '4px',
              display: 'inline-block',
              textTransform: 'uppercase',
            }}
          >
            Orden / Cotización N° {quote.folio}
          </div>
          <div style={{ fontSize: '12px', color: '#e2e8f0', marginTop: '8px' }}>
            Emisión: {formatDateCL(quote.fecha)}
          </div>
          <div style={{ fontSize: '12px', color: '#cbd5e1' }}>Validez: {quote.validez || '15 días'}</div>
        </div>
      </div>

      {/* Body */}
      <div style={{ padding: '26px 40px', flex: 1, display: 'flex', flexDirection: 'column' }}>
        <div
          style={{
            display: 'grid',
            gridTemplateColumns: '1.2fr 1fr',
            gap: '14px',
            marginBottom: '20px',
            padding: '14px 16px',
            backgroundColor: '#f8fafc',
            border: '1px solid #cbd5e1',
            borderRadius: '6px',
          }}
        >
          <div>
            <div style={{ fontSize: '10.5px', fontWeight: 700, color: amber, textTransform: 'uppercase' }}>
              Datos del Cliente
            </div>
            <div style={{ fontSize: '14.5px', fontWeight: 700, marginTop: '2px' }}>
              {getDisplayClientName(quote.client)}
            </div>
            {quote.client.direccion && (
              <div style={{ fontSize: '12px', color: '#475569', marginTop: '2px' }}>{quote.client.direccion}</div>
            )}
          </div>
          <div style={{ fontSize: '12px', color: '#334155' }}>
            <div>
              <strong>RUT:</strong> {quote.client.rut || '—'}
            </div>
            <div>
              <strong>Contacto:</strong> {quote.client.contacto || '—'}
            </div>
            <div>
              <strong>Fono / Correo:</strong> {[quote.client.telefono, quote.client.correo].filter(Boolean).join(' · ') || '—'}
            </div>
          </div>
        </div>

        {renderSection('1. Mano de Obra / Servicio Técnico', laborItems, '#334155', '#ffffff')}
        {renderSection('2. Repuestos / Materiales', partItems, '#fef3c7', '#92400e')}

        {/* Technical notes & Warranty + Totals */}
        <div style={{ display: 'grid', gridTemplateColumns: '1.25fr 0.9fr', gap: '18px', marginTop: 'auto', paddingTop: '12px' }}>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
            <div style={{ border: '1px solid #fde68a', backgroundColor: '#fffbeb', borderRadius: '6px', padding: '10px 14px' }}>
              <div style={{ fontSize: '11px', fontWeight: 700, color: '#b45309', textTransform: 'uppercase' }}>
                Garantía del Servicio
              </div>
              <div style={{ fontSize: '12px', color: '#78350f', marginTop: '3px' }}>
                {quote.extras.garantia || '90 días por mano de obra'}
              </div>
            </div>
            {(quote.extras.observacionesTecnicas || quote.observaciones) && (
              <div style={{ border: '1px solid #cbd5e1', backgroundColor: '#f8fafc', borderRadius: '6px', padding: '10px 14px' }}>
                <div style={{ fontSize: '11px', fontWeight: 700, color: graphite, textTransform: 'uppercase' }}>
                  Observaciones Técnicas
                </div>
                <div style={{ fontSize: '12px', color: '#334155', marginTop: '3px', whiteSpace: 'pre-line' }}>
                  {[quote.extras.observacionesTecnicas, quote.observaciones].filter(Boolean).join('\n')}
                </div>
              </div>
            )}
          </div>

          <div style={{ border: `1px solid ${graphite}`, borderRadius: '6px', overflow: 'hidden', alignSelf: 'start' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', padding: '9px 14px', fontSize: '12.5px', borderBottom: '1px solid #e2e8f0' }}>
              <span>Neto</span>
              <strong>{formatCLP(totals.neto)}</strong>
            </div>
            {quote.incluirIva && (
              <div style={{ display: 'flex', justifyContent: 'space-between', padding: '9px 14px', fontSize: '12.5px', borderBottom: '1px solid #e2e8f0' }}>
                <span>IVA (19%)</span>
                <strong>{formatCLP(totals.iva)}</strong>
              </div>
            )}
            <div style={{ display: 'flex', justifyContent: 'space-between', padding: '12px 14px', fontSize: '15px', fontWeight: 800, backgroundColor: graphite, color: '#ffffff' }}>
              <span>TOTAL</span>
              <span style={{ color: '#fbbf24' }}>{formatCLP(totals.total)}</span>
            </div>
          </div>
        </div>
      </div>

      {/* Footer */}
      <div style={{ padding: '14px 40px 20px', borderTop: '1px solid #cbd5e1', fontSize: '11px', color: '#475569', display: 'flex', justifyContent: 'space-between' }}>
        <span>{hasBankDetails(business) ? `Transferencia: ${formatBankLine(business)}` : 'Servicio técnico garantizado'}</span>
        <span>{business.direccion || ''}</span>
      </div>
    </div>
  )
}

/* ============================================================================
 * 4. INDUSTRIAL / OBRA / MAESTRANZA — Bordes completos estilo planilla técnica,
 *    casillas de N° Orden de Compra, Plazo, Condiciones de pago, Lugar y doble firma.
 * ============================================================================ */
function IndustrialTemplate({ quote, business, totals, sheetId }: TemplateProps) {
  const borderCol = '#334155'

  return (
    <div id={sheetId} style={{ ...A4_BASE_STYLE, padding: '32px 36px', backgroundColor: '#ffffff' }}>
      {/* Outer Technical Frame */}
      <div style={{ border: `2px solid ${borderCol}`, flex: 1, display: 'flex', flexDirection: 'column' }}>
        {/* Header Grid */}
        <div style={{ display: 'grid', gridTemplateColumns: '1.6fr 1fr', borderBottom: `2px solid ${borderCol}` }}>
          <div style={{ padding: '16px 18px', borderRight: `2px solid ${borderCol}`, display: 'flex', gap: '14px', alignItems: 'center' }}>
            {business.logoBase64 && (
              <img src={business.logoBase64} alt="Logo" style={{ maxWidth: '64px', maxHeight: '64px', objectFit: 'contain' }} />
            )}
            <div>
              <div style={{ fontSize: '18px', fontWeight: 800, textTransform: 'uppercase', color: '#0f172a' }}>
                {getDisplayBusinessName(business)}
              </div>
              {business.giro && <div style={{ fontSize: '11px', color: '#475569' }}>{business.giro}</div>}
              <div style={{ fontSize: '11px', color: '#334155', marginTop: '4px' }}>
                {[business.rut ? `RUT: ${business.rut}` : '', business.telefono, business.correo].filter(Boolean).join(' | ')}
              </div>
              {business.direccion && <div style={{ fontSize: '10.5px', color: '#64748b' }}>{business.direccion}</div>}
            </div>
          </div>

          <div style={{ backgroundColor: '#f1f5f9', padding: '16px 18px', display: 'flex', flexDirection: 'column', justifyContent: 'center', textAlign: 'center' }}>
            <div style={{ fontSize: '11px', fontWeight: 700, letterSpacing: '0.12em', textTransform: 'uppercase', color: '#334155' }}>
              Cotización Técnica
            </div>
            <div style={{ fontSize: '24px', fontWeight: 900, color: '#0f172a', margin: '2px 0' }}>N° {quote.folio}</div>
            <div style={{ fontSize: '11.5px', color: '#475569' }}>
              Fecha: {formatDateCL(quote.fecha)} · Validez: {quote.validez || '15 días'}
            </div>
          </div>
        </div>

        {/* Client & Commercial Conditions Matrix */}
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', borderBottom: `2px solid ${borderCol}`, fontSize: '11.5px' }}>
          <div style={{ padding: '12px 16px', borderRight: `1px solid ${borderCol}` }}>
            <div style={{ fontWeight: 700, textTransform: 'uppercase', fontSize: '10px', color: '#475569', marginBottom: '4px' }}>
              Mandante / Cliente
            </div>
            <div style={{ fontWeight: 700, fontSize: '13.5px' }}>{getDisplayClientName(quote.client)}</div>
            <div>RUT: {quote.client.rut || '—'} · At.: {quote.client.contacto || '—'}</div>
            <div>Fono: {quote.client.telefono || '—'} · {quote.client.correo || '—'}</div>
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr' }}>
            <div style={{ padding: '8px 12px', borderRight: `1px solid ${borderCol}`, borderBottom: `1px solid ${borderCol}` }}>
              <div style={{ fontSize: '9.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>N° Orden Compra</div>
              <div style={{ fontWeight: 600, marginTop: '2px' }}>{quote.extras.ordenCompra || 'Por emitir'}</div>
            </div>
            <div style={{ padding: '8px 12px', borderBottom: `1px solid ${borderCol}` }}>
              <div style={{ fontSize: '9.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Plazo Entrega</div>
              <div style={{ fontWeight: 600, marginTop: '2px' }}>{quote.extras.plazo || 'A convenir'}</div>
            </div>
            <div style={{ padding: '8px 12px', borderRight: `1px solid ${borderCol}` }}>
              <div style={{ fontSize: '9.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Condiciones Pago</div>
              <div style={{ fontWeight: 600, marginTop: '2px' }}>{quote.extras.condicionesPago || 'Contado'}</div>
            </div>
            <div style={{ padding: '8px 12px' }}>
              <div style={{ fontSize: '9.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>Lugar / Faena</div>
              <div style={{ fontWeight: 600, marginTop: '2px' }}>{quote.extras.lugar || quote.client.direccion || 'Por definir'}</div>
            </div>
          </div>
        </div>

        {/* Full-Bordered Item Table */}
        <div style={{ flex: 1 }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px' }}>
            <thead>
              <tr style={{ backgroundColor: '#1e293b', color: '#ffffff' }}>
                <th style={{ padding: '9px 10px', textAlign: 'center', width: '44px', borderRight: '1px solid #475569' }}>#</th>
                <th style={{ padding: '9px 10px', textAlign: 'left', borderRight: '1px solid #475569' }}>Descripción / Especificación</th>
                <th style={{ padding: '9px 8px', textAlign: 'center', width: '65px', borderRight: '1px solid #475569' }}>Cant.</th>
                <th style={{ padding: '9px 8px', textAlign: 'center', width: '65px', borderRight: '1px solid #475569' }}>Unid.</th>
                <th style={{ padding: '9px 10px', textAlign: 'right', width: '105px', borderRight: '1px solid #475569' }}>V. Unitario</th>
                <th style={{ padding: '9px 10px', textAlign: 'right', width: '115px' }}>Total</th>
              </tr>
            </thead>
            <tbody>
              {quote.items.map((item, idx) => (
                <tr key={item.id} style={{ borderBottom: '1px solid #cbd5e1' }}>
                  <td style={{ padding: '8px 10px', textAlign: 'center', borderRight: '1px solid #cbd5e1', color: '#64748b' }}>
                    {idx + 1}
                  </td>
                  <td style={{ padding: '8px 10px', borderRight: '1px solid #cbd5e1' }}>
                    {item.descripcion || <span style={{ color: '#94a3b8' }}>Sin descripción</span>}
                  </td>
                  <td style={{ padding: '8px 8px', textAlign: 'center', borderRight: '1px solid #cbd5e1' }}>{item.cantidad}</td>
                  <td style={{ padding: '8px 8px', textAlign: 'center', borderRight: '1px solid #cbd5e1', color: '#475569' }}>
                    {item.unidad || 'un'}
                  </td>
                  <td style={{ padding: '8px 10px', textAlign: 'right', borderRight: '1px solid #cbd5e1' }}>
                    {formatCLP(item.valorUnitario)}
                  </td>
                  <td style={{ padding: '8px 10px', textAlign: 'right', fontWeight: 700 }}>
                    {formatCLP(calculateItemTotal(item))}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {/* Totals & Notes */}
        <div style={{ display: 'grid', gridTemplateColumns: '1.4fr 1fr', borderTop: `2px solid ${borderCol}` }}>
          <div style={{ padding: '12px 16px', borderRight: `2px solid ${borderCol}`, fontSize: '11.5px' }}>
            <div style={{ fontWeight: 700, textTransform: 'uppercase', fontSize: '10px', color: '#475569' }}>
              Observaciones / Alcance
            </div>
            <div style={{ marginTop: '4px', color: '#334155', whiteSpace: 'pre-line' }}>
              {quote.observaciones || 'Valores expresados en pesos chilenos (CLP).'}
            </div>
            {hasBankDetails(business) && (
              <div style={{ marginTop: '8px', color: '#0f172a' }}>
                <strong>Transferencia:</strong> {formatBankLine(business)}
              </div>
            )}
          </div>
          <div>
            <div style={{ display: 'flex', justifyContent: 'space-between', padding: '8px 14px', borderBottom: '1px solid #cbd5e1', fontSize: '12px' }}>
              <span>SUBTOTAL NETO</span>
              <strong>{formatCLP(totals.neto)}</strong>
            </div>
            {quote.incluirIva && (
              <div style={{ display: 'flex', justifyContent: 'space-between', padding: '8px 14px', borderBottom: '1px solid #cbd5e1', fontSize: '12px' }}>
                <span>IVA (19%)</span>
                <strong>{formatCLP(totals.iva)}</strong>
              </div>
            )}
            <div style={{ display: 'flex', justifyContent: 'space-between', padding: '11px 14px', backgroundColor: '#1e293b', color: '#ffffff', fontSize: '14.5px', fontWeight: 800 }}>
              <span>TOTAL GENERAL</span>
              <span>{formatCLP(totals.total)}</span>
            </div>
          </div>
        </div>

        {/* Double Signature Line */}
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', borderTop: `2px solid ${borderCol}`, padding: '34px 28px 18px', gap: '48px' }}>
          <div style={{ textAlign: 'center' }}>
            <div style={{ borderTop: '1px solid #334155', paddingTop: '6px', fontSize: '11px', fontWeight: 600 }}>
              Emitido por: {getDisplayBusinessName(business)}
            </div>
          </div>
          <div style={{ textAlign: 'center' }}>
            <div style={{ borderTop: '1px solid #334155', paddingTop: '6px', fontSize: '11px', fontWeight: 600 }}>
              Aceptación Cliente (Nombre / Firma / Timbre)
            </div>
          </div>
        </div>
      </div>
    </div>
  )
}

/* ============================================================================
 * 5. EVENTOS / PACKS — Fondo crema suave (#faf7f2), acento tierra (#7c5c43),
 *    estilo editorial con Fecha del evento, N° personas, Abono reserva (50%) y Saldo.
 * ============================================================================ */
function EventosTemplate({ quote, business, totals, sheetId }: TemplateProps) {
  const cream = '#faf7f2'
  const earth = '#7c5c43'
  const darkEarth = '#433022'
  const abonoPct = Math.min(100, Math.max(0, quote.extras.porcentajeAbono || 50))
  const abonoMonto = Math.round((totals.total * abonoPct) / 100)
  const saldoMonto = totals.total - abonoMonto

  return (
    <div id={sheetId} style={{ ...A4_BASE_STYLE, backgroundColor: cream, padding: '44px 48px', color: darkEarth }}>
      {/* Editorial Header */}
      <div style={{ textAlign: 'center', borderBottom: `1px solid #d6cbbd`, paddingBottom: '24px', marginBottom: '24px' }}>
        {business.logoBase64 && (
          <img
            src={business.logoBase64}
            alt="Logo"
            style={{ maxWidth: '72px', maxHeight: '72px', objectFit: 'contain', margin: '0 auto 10px', borderRadius: '8px' }}
          />
        )}
        <div style={{ fontSize: '24px', fontWeight: 700, fontFamily: "Georgia, 'Times New Roman', serif", color: darkEarth }}>
          {getDisplayBusinessName(business)}
        </div>
        {business.giro && (
          <div style={{ fontSize: '12px', color: earth, letterSpacing: '0.08em', textTransform: 'uppercase', marginTop: '4px' }}>
            {business.giro}
          </div>
        )}
        <div style={{ fontSize: '11.5px', color: '#78685a', marginTop: '6px' }}>
          {[business.telefono, business.correo, business.rut ? `RUT ${business.rut}` : ''].filter(Boolean).join(' · ')}
        </div>
      </div>

      {/* Proposal Banner */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '22px' }}>
        <div>
          <div style={{ fontSize: '10.5px', textTransform: 'uppercase', letterSpacing: '0.12em', color: earth }}>
            Propuesta de Evento / Pack
          </div>
          <div style={{ fontSize: '20px', fontWeight: 700, fontFamily: "Georgia, 'Times New Roman', serif" }}>
            {getDisplayClientName(quote.client)}
          </div>
          {quote.client.contacto && (
            <div style={{ fontSize: '12px', color: '#6b5b4e' }}>Atención: {quote.client.contacto}</div>
          )}
        </div>
        <div style={{ textAlign: 'right' }}>
          <div style={{ fontSize: '15px', fontWeight: 700, color: earth }}>Cotización N° {quote.folio}</div>
          <div style={{ fontSize: '12px', color: '#78685a' }}>Emitida el {formatDateCL(quote.fecha)}</div>
          <div style={{ fontSize: '11.5px', color: '#78685a' }}>Validez: {quote.validez || '15 días'}</div>
        </div>
      </div>

      {/* Event Details Pill Strip */}
      <div
        style={{
          display: 'grid',
          gridTemplateColumns: '1fr 1fr 1fr',
          gap: '12px',
          backgroundColor: '#f3ede4',
          border: '1px solid #e2d7c8',
          borderRadius: '10px',
          padding: '14px 18px',
          marginBottom: '24px',
        }}
      >
        <div>
          <div style={{ fontSize: '10px', textTransform: 'uppercase', letterSpacing: '0.08em', color: earth }}>
            Fecha del Evento
          </div>
          <div style={{ fontSize: '13.5px', fontWeight: 700, marginTop: '2px' }}>
            {quote.extras.fechaEvento ? formatDateCL(quote.extras.fechaEvento) : 'Por confirmar'}
          </div>
        </div>
        <div>
          <div style={{ fontSize: '10px', textTransform: 'uppercase', letterSpacing: '0.08em', color: earth }}>
            N° Personas / Invitados
          </div>
          <div style={{ fontSize: '13.5px', fontWeight: 700, marginTop: '2px' }}>
            {quote.extras.numeroPersonas || 'Por confirmar'}
          </div>
        </div>
        <div>
          <div style={{ fontSize: '10px', textTransform: 'uppercase', letterSpacing: '0.08em', color: earth }}>
            Contacto Cliente
          </div>
          <div style={{ fontSize: '12.5px', fontWeight: 600, marginTop: '2px' }}>
            {quote.client.telefono || quote.client.correo || '—'}
          </div>
        </div>
      </div>

      {/* Items */}
      <div style={{ flex: 1 }}>
        <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12.5px' }}>
          <thead>
            <tr style={{ borderBottom: `2px solid ${earth}`, color: earth }}>
              <th style={{ textAlign: 'left', padding: '10px 8px', fontWeight: 700 }}>Pack / Servicio</th>
              <th style={{ textAlign: 'center', padding: '10px 8px', width: '70px' }}>Cant.</th>
              <th style={{ textAlign: 'right', padding: '10px 8px', width: '110px' }}>Valor Unit.</th>
              <th style={{ textAlign: 'right', padding: '10px 8px', width: '115px' }}>Subtotal</th>
            </tr>
          </thead>
          <tbody>
            {quote.items.map((item) => (
              <tr key={item.id} style={{ borderBottom: '1px solid #e5ddd1' }}>
                <td style={{ padding: '12px 8px' }}>
                  {item.descripcion || <span style={{ color: '#a89a8c' }}>Servicio sin descripción</span>}
                </td>
                <td style={{ padding: '12px 8px', textAlign: 'center', color: '#6b5b4e' }}>
                  {item.cantidad} {item.unidad || 'un'}
                </td>
                <td style={{ padding: '12px 8px', textAlign: 'right', color: '#6b5b4e' }}>
                  {formatCLP(item.valorUnitario)}
                </td>
                <td style={{ padding: '12px 8px', textAlign: 'right', fontWeight: 700 }}>
                  {formatCLP(calculateItemTotal(item))}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Financial Breakdown with Abono & Saldo */}
      <div style={{ display: 'grid', gridTemplateColumns: '1.15fr 1fr', gap: '24px', marginTop: '24px', alignItems: 'end' }}>
        <div>
          {quote.observaciones.trim() && (
            <div style={{ fontSize: '12px', color: '#5c4b3c', marginBottom: '12px', whiteSpace: 'pre-line' }}>
              <strong style={{ color: earth }}>Detalles incluidos:</strong>
              <div>{quote.observaciones}</div>
            </div>
          )}
          {hasBankDetails(business) && (
            <div style={{ fontSize: '11.5px', color: '#6b5b4e', backgroundColor: '#f3ede4', padding: '10px 14px', borderRadius: '8px' }}>
              <strong style={{ color: darkEarth }}>Reserva mediante transferencia:</strong>
              <div style={{ marginTop: '2px' }}>{formatBankLine(business)}</div>
            </div>
          )}
        </div>

        <div style={{ backgroundColor: '#ffffff', border: '1px solid #dfd3c3', borderRadius: '10px', padding: '16px 18px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12.5px', marginBottom: '6px' }}>
            <span style={{ color: '#78685a' }}>Subtotal Neto</span>
            <span>{formatCLP(totals.neto)}</span>
          </div>
          {quote.incluirIva && (
            <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12.5px', marginBottom: '8px' }}>
              <span style={{ color: '#78685a' }}>IVA (19%)</span>
              <span>{formatCLP(totals.iva)}</span>
            </div>
          )}
          <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '17px', fontWeight: 800, color: darkEarth, borderTop: '1px solid #e5ddd1', paddingTop: '8px', marginBottom: '10px' }}>
            <span>Total Propuesta</span>
            <span>{formatCLP(totals.total)}</span>
          </div>
          <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12.5px', color: earth, fontWeight: 700, backgroundColor: '#f3ede4', padding: '7px 10px', borderRadius: '6px', marginBottom: '4px' }}>
            <span>Abono reserva ({abonoPct}%)</span>
            <span>{formatCLP(abonoMonto)}</span>
          </div>
          <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12.5px', color: '#5c4b3c', padding: '4px 10px' }}>
            <span>Saldo ({100 - abonoPct}%)</span>
            <span>{formatCLP(saldoMonto)}</span>
          </div>
        </div>
      </div>
    </div>
  )
}
