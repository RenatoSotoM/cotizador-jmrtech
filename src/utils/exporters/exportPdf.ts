import html2canvas from 'html2canvas'
import { jsPDF } from 'jspdf'
import type { QuoteData } from '../../types/quote'
import { sanitizeFileName } from '../formatters'

const A4_WIDTH_PX = 794

export async function exportQuoteToPdf(sourceElementId: string, quote: QuoteData): Promise<void> {
  const element = document.getElementById(sourceElementId)
  if (!element) {
    throw new Error('No se encontró la plantilla A4 para exportar a PDF.')
  }

  if (document.fonts?.ready) {
    await document.fonts.ready
  }

  const sheetBg = quote.templateId === 'eventos' ? '#faf7f2' : '#ffffff'

  const canvas = await html2canvas(element, {
    scale: 2,
    useCORS: true,
    allowTaint: true,
    backgroundColor: sheetBg,
    width: A4_WIDTH_PX,
    windowWidth: A4_WIDTH_PX,
    scrollX: 0,
    scrollY: 0,
    onclone: (clonedDoc) => {
      // Remove Tailwind v4 stylesheets that contain oklch() colors unsupported by html2canvas;
      // QuoteA4Sheet uses self-contained hex inline styles.
      clonedDoc.querySelectorAll('style, link[rel="stylesheet"]').forEach((node) => node.remove())
      const resetStyle = clonedDoc.createElement('style')
      resetStyle.textContent = '*, *::before, *::after { box-sizing: border-box; }'
      clonedDoc.head.appendChild(resetStyle)
      clonedDoc.documentElement.style.colorScheme = 'light'
      clonedDoc.body.style.margin = '0'
      clonedDoc.body.style.backgroundColor = sheetBg
      clonedDoc.body.style.color = '#0f172a'

      const clonedSheet = clonedDoc.getElementById(sourceElementId)
      if (clonedSheet?.parentElement) {
        clonedSheet.parentElement.style.left = '0'
        clonedSheet.parentElement.style.top = '0'
      }
    },
  })

  const imgData = canvas.toDataURL('image/png')
  const pdf = new jsPDF({
    orientation: 'portrait',
    unit: 'mm',
    format: 'a4',
    compress: true,
  })

  const pageWidth = pdf.internal.pageSize.getWidth()
  const pageHeight = pdf.internal.pageSize.getHeight()
  const imgWidth = pageWidth
  const imgHeight = (canvas.height * imgWidth) / canvas.width

  let heightLeft = imgHeight
  let position = 0

  pdf.addImage(imgData, 'PNG', 0, position, imgWidth, imgHeight, undefined, 'FAST')
  heightLeft -= pageHeight

  while (heightLeft > 2) {
    position = heightLeft - imgHeight
    pdf.addPage()
    pdf.addImage(imgData, 'PNG', 0, position, imgWidth, imgHeight, undefined, 'FAST')
    heightLeft -= pageHeight
  }

  const sanitizedClient = quote.client.nombre.trim() ? sanitizeFileName(quote.client.nombre) : ''
  const clientSlug = sanitizedClient ? `-${sanitizedClient}` : ''
  const fileName = `Cotizacion-${quote.folio}${clientSlug}.pdf`
  pdf.save(fileName)
}
