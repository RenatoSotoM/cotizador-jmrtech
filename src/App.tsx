import {
  Building2,
  Download,
  Eye,
  FileSpreadsheet,
  FileText,
  FileType2,
  PenLine,
  PlusCircle,
  WifiOff,
  CheckCircle2,
} from 'lucide-react'
import { useEffect, useState } from 'react'
import { BusinessSettingsModal } from './components/BusinessSettingsModal'
import { IosInstallModal } from './components/IosInstallModal'
import { QuoteForm } from './components/QuoteForm'
import { SplashScreen } from './components/SplashScreen'
import { A4Preview } from './components/templates/A4Preview'
import { QuoteA4Sheet } from './components/templates/QuoteA4Sheet'
import { usePwa } from './hooks/usePwa'
import type { BusinessConfig, QuoteData } from './types/quote'
import { exportQuoteToExcel } from './utils/exporters/exportExcel'
import { exportQuoteToPdf } from './utils/exporters/exportPdf'
import { exportQuoteToWord } from './utils/exporters/exportWord'
import { formatFolio } from './utils/formatters'
import {
  createDefaultQuote,
  loadBusinessConfig,
  loadDraftQuote,
  saveBusinessConfig,
  saveDraftQuote,
} from './utils/storage'

const EXPORT_SHEET_ID = 'jmr-a4-export-sheet'

export function App() {
  const [business, setBusiness] = useState<BusinessConfig>(() => loadBusinessConfig())
  const [quote, setQuote] = useState<QuoteData>(() => loadDraftQuote(loadBusinessConfig().folioCorrelativo))
  const [mobileTab, setMobileTab] = useState<'form' | 'preview'>('form')
  const [settingsOpen, setSettingsOpen] = useState(false)
  const [iosGuideOpen, setIosGuideOpen] = useState(false)
  const [exporting, setExporting] = useState<'pdf' | 'excel' | 'word' | null>(null)
  const [feedback, setFeedback] = useState<{ type: 'ok' | 'err'; text: string } | null>(null)

  const pwa = usePwa()

  useEffect(() => {
    saveDraftQuote(quote)
  }, [quote])

  useEffect(() => {
    if (!feedback) return
    const t = window.setTimeout(() => setFeedback(null), 4000)
    return () => window.clearTimeout(t)
  }, [feedback])

  const handleSaveBusiness = (next: BusinessConfig) => {
    setBusiness(next)
    saveBusinessConfig(next)
    setFeedback({ type: 'ok', text: 'Datos del negocio guardados localmente.' })
  }

  const handleNewQuote = () => {
    const nextFolioNum = business.folioCorrelativo + 1
    const updatedBiz = { ...business, folioCorrelativo: nextFolioNum }
    setBusiness(updatedBiz)
    saveBusinessConfig(updatedBiz)

    const fresh = createDefaultQuote(nextFolioNum)
    fresh.templateId = quote.templateId
    fresh.incluirIva = quote.incluirIva
    setQuote(fresh)
    setFeedback({ type: 'ok', text: `Nueva cotización N° ${formatFolio(nextFolioNum)} lista.` })
  }

  const handleExport = async (kind: 'pdf' | 'excel' | 'word') => {
    setExporting(kind)
    setFeedback(null)
    try {
      if (kind === 'pdf') {
        await exportQuoteToPdf(EXPORT_SHEET_ID, quote)
        setFeedback({ type: 'ok', text: `PDF N° ${quote.folio} descargado.` })
      } else if (kind === 'excel') {
        exportQuoteToExcel(quote, business)
        setFeedback({ type: 'ok', text: `Excel N° ${quote.folio} descargado.` })
      } else {
        await exportQuoteToWord(quote, business)
        setFeedback({ type: 'ok', text: `Word N° ${quote.folio} descargado.` })
      }
    } catch (err) {
      setFeedback({
        type: 'err',
        text: err instanceof Error ? err.message : 'Ocurrió un error al exportar.',
      })
    } finally {
      setExporting(null)
    }
  }

  const handleInstallClick = async () => {
    if (pwa.canInstallPrompt) {
      await pwa.triggerInstall()
    } else if (pwa.isIosInstallable) {
      setIosGuideOpen(true)
    }
  }

  return (
    <>
      <SplashScreen />

      <div className="min-h-svh flex flex-col bg-slate-100 text-slate-900">
        {/* Top Navbar */}
        <header className="sticky top-0 z-30 border-b border-slate-200 bg-white/95 backdrop-blur-xs">
          <div className="mx-auto flex max-w-[1440px] flex-wrap items-center justify-between gap-2 px-3 py-2.5 sm:px-6">
            <div className="flex items-center gap-2.5">
              <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-slate-900 text-white shadow-xs">
                <FileText className="h-4.5 w-4.5" />
              </div>
              <div>
                <div className="flex items-center gap-2">
                  <h1 className="text-base font-bold tracking-tight text-slate-900 leading-none">
                    JMR Cotizador
                  </h1>
                  {!pwa.isOnline && (
                    <span className="inline-flex items-center gap-1 rounded-full bg-amber-100 px-2 py-0.5 text-[11px] font-semibold text-amber-800">
                      <WifiOff className="h-3 w-3" />
                      Sin conexión
                    </span>
                  )}
                </div>
                <div className="mt-0.5 flex items-center gap-1.5 text-[11px] text-slate-500">
                  {pwa.isOfflineReady ? (
                    <span className="inline-flex items-center gap-1 text-emerald-700 font-medium">
                      <CheckCircle2 className="h-3 w-3" />
                      Lista para usar sin internet
                    </span>
                  ) : (
                    <span>PDF · Excel · Word</span>
                  )}
                </div>
              </div>
            </div>

            <div className="flex items-center gap-2">
              {(pwa.canInstallPrompt || pwa.isIosInstallable) && (
                <button
                  type="button"
                  onClick={handleInstallClick}
                  className="inline-flex min-h-[40px] items-center gap-1.5 rounded-xl border border-blue-200 bg-blue-50 px-3 text-xs font-semibold text-blue-700 hover:bg-blue-100"
                >
                  <Download className="h-3.5 w-3.5" />
                  <span>Instalar App</span>
                </button>
              )}

              <button
                type="button"
                onClick={handleNewQuote}
                title="Incrementar folio y limpiar cotización"
                className="inline-flex min-h-[40px] items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                <PlusCircle className="h-3.5 w-3.5" />
                <span className="hidden sm:inline">Nueva</span>
              </button>

              <button
                type="button"
                onClick={() => setSettingsOpen(true)}
                className="inline-flex min-h-[40px] items-center gap-1.5 rounded-xl bg-slate-900 px-3.5 text-xs font-semibold text-white hover:bg-slate-800"
              >
                <Building2 className="h-3.5 w-3.5" />
                <span>Mis datos</span>
              </button>
            </div>
          </div>

          {/* Mobile Tab Switcher */}
          <div className="grid grid-cols-2 border-t border-slate-200 bg-slate-50 lg:hidden">
            <button
              type="button"
              onClick={() => setMobileTab('form')}
              className={`flex min-h-[44px] items-center justify-center gap-2 text-xs font-semibold transition-colors ${
                mobileTab === 'form'
                  ? 'border-b-2 border-slate-900 bg-white text-slate-900'
                  : 'text-slate-500 hover:text-slate-800'
              }`}
            >
              <PenLine className="h-4 w-4" />
              Editar cotización
            </button>
            <button
              type="button"
              onClick={() => setMobileTab('preview')}
              className={`flex min-h-[44px] items-center justify-center gap-2 text-xs font-semibold transition-colors ${
                mobileTab === 'preview'
                  ? 'border-b-2 border-slate-900 bg-white text-slate-900'
                  : 'text-slate-500 hover:text-slate-800'
              }`}
            >
              <Eye className="h-4 w-4" />
              Vista Previa A4
            </button>
          </div>
        </header>

        {/* Feedback Toast */}
        {feedback && (
          <div className="fixed bottom-20 left-1/2 z-40 -translate-x-1/2 lg:bottom-6" role="status" aria-live="polite">
            <div
              className={`rounded-xl px-4 py-2.5 text-xs font-semibold shadow-lg ${
                feedback.type === 'ok' ? 'bg-slate-900 text-white' : 'bg-red-600 text-white'
              }`}
            >
              {feedback.text}
            </div>
          </div>
        )}

        {/* Main Split Workspace */}
        <main className="mx-auto w-full max-w-[1440px] flex-1 px-3 py-4 sm:px-6 sm:py-6">
          <div className="grid grid-cols-1 gap-6 lg:grid-cols-12 lg:items-start">
            {/* Left: Form */}
            <div className={`lg:col-span-6 xl:col-span-5 ${mobileTab === 'form' ? 'block' : 'hidden lg:block'}`}>
              <QuoteForm quote={quote} onChange={setQuote} />
            </div>

            {/* Right: Live A4 Preview + Export Bar */}
            <div
              className={`lg:col-span-6 xl:col-span-7 lg:sticky lg:top-20 space-y-4 ${
                mobileTab === 'preview' ? 'block' : 'hidden lg:block'
              }`}
            >
              {/* Export Action Bar */}
              <div className="flex flex-wrap items-center justify-between gap-2 rounded-2xl border border-slate-200 bg-white p-3 sm:px-4 shadow-xs">
                <span className="text-xs font-semibold text-slate-600">Exportar cotización N° {quote.folio}</span>
                <div className="grid grid-cols-3 gap-2 w-full sm:w-auto">
                  <button
                    type="button"
                    disabled={exporting !== null}
                    onClick={() => handleExport('pdf')}
                    className="inline-flex min-h-[44px] items-center justify-center gap-1.5 rounded-xl bg-red-600 px-3.5 text-xs font-semibold text-white hover:bg-red-700 disabled:opacity-60"
                  >
                    <FileText className="h-4 w-4" />
                    <span>{exporting === 'pdf' ? 'Generando...' : 'PDF'}</span>
                  </button>
                  <button
                    type="button"
                    disabled={exporting !== null}
                    onClick={() => handleExport('excel')}
                    className="inline-flex min-h-[44px] items-center justify-center gap-1.5 rounded-xl bg-emerald-600 px-3.5 text-xs font-semibold text-white hover:bg-emerald-700 disabled:opacity-60"
                  >
                    <FileSpreadsheet className="h-4 w-4" />
                    <span>{exporting === 'excel' ? 'Generando...' : 'Excel'}</span>
                  </button>
                  <button
                    type="button"
                    disabled={exporting !== null}
                    onClick={() => handleExport('word')}
                    className="inline-flex min-h-[44px] items-center justify-center gap-1.5 rounded-xl bg-blue-600 px-3.5 text-xs font-semibold text-white hover:bg-blue-700 disabled:opacity-60"
                  >
                    <FileType2 className="h-4 w-4" />
                    <span>{exporting === 'word' ? 'Generando...' : 'Word'}</span>
                  </button>
                </div>
              </div>

              {/* Scaled A4 Sheet */}
              <div className="rounded-2xl border border-slate-200 bg-slate-200/70 p-2 sm:p-5">
                <A4Preview quote={quote} business={business} />
              </div>
            </div>
          </div>
        </main>

        {/* Mobile Sticky Export Bar (when editing on mobile) */}
        {mobileTab === 'form' && (
          <div className="sticky bottom-0 z-20 border-t border-slate-200 bg-white/95 p-2.5 backdrop-blur-xs lg:hidden">
            <div className="grid grid-cols-3 gap-2">
              <button
                type="button"
                disabled={exporting !== null}
                onClick={() => handleExport('pdf')}
                className="inline-flex min-h-[44px] items-center justify-center gap-1.5 rounded-xl bg-red-600 text-xs font-semibold text-white"
              >
                <FileText className="h-4 w-4" />
                PDF
              </button>
              <button
                type="button"
                disabled={exporting !== null}
                onClick={() => handleExport('excel')}
                className="inline-flex min-h-[44px] items-center justify-center gap-1.5 rounded-xl bg-emerald-600 text-xs font-semibold text-white"
              >
                <FileSpreadsheet className="h-4 w-4" />
                Excel
              </button>
              <button
                type="button"
                disabled={exporting !== null}
                onClick={() => handleExport('word')}
                className="inline-flex min-h-[44px] items-center justify-center gap-1.5 rounded-xl bg-blue-600 text-xs font-semibold text-white"
              >
                <FileType2 className="h-4 w-4" />
                Word
              </button>
            </div>
          </div>
        )}

        {/* Discreet Credit Footer */}
        <footer className="border-t border-slate-200 bg-white py-3.5 text-center text-xs text-slate-500">
          <a
            href="https://jmrtech.cl"
            target="_blank"
            rel="noopener noreferrer"
            className="inline-flex items-center gap-1 font-medium text-slate-500 hover:text-slate-800 transition-colors"
          >
            Hecho por JMR Tech (@jmrtech.cl)
          </a>
        </footer>
      </div>

      {/* Offscreen Unscaled A4 Sheet for Crisp PDF Export */}
      <div
        aria-hidden="true"
        style={{
          position: 'fixed',
          left: '-10000px',
          top: 0,
          width: '794px',
          pointerEvents: 'none',
          zIndex: -1,
        }}
      >
        <QuoteA4Sheet quote={quote} business={business} sheetId={EXPORT_SHEET_ID} />
      </div>

      <BusinessSettingsModal
        open={settingsOpen}
        config={business}
        onClose={() => setSettingsOpen(false)}
        onSave={handleSaveBusiness}
      />

      <IosInstallModal open={iosGuideOpen} onClose={() => setIosGuideOpen(false)} />
    </>
  )
}

export default App
