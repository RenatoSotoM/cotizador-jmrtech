import html2canvas from 'html2canvas'
import { jsPDF } from 'jspdf'
import type { QuoteData } from '../../types/quote'
import { sanitizeFileName } from '../formatters'

export async function exportQuoteToPdf(sourceElementId: string, quote: QuoteData): Promise<void> {
  const element = document.getElementById(sourceElementId)
  if (!element) {
    throw new Error('No se encontró la plantilla A4 para exportar a PDF.')
  }

  const canvas = await html2canvas(element, {
    scale: 2,
    useCORS: true,
    allowTaint: true,
    backgroundColor: quote.templateId === 'eventos' ? '#faf7f2' : '#ffffff',
    width: 794,
    windowWidth: 794,
    onclone: (clonedDoc) => {
      // Remove Tailwind v4 stylesheets that contain oklch() colors unsupported by html2canvas;
      // QuoteA4Sheet uses self-contained hex inline styles.
      clonedDoc.querySelectorAll('style, link[rel="stylesheet"]').forEach((node) => node.remove())
      const resetStyle = clonedDoc.createElement('style')
      resetStyle.textContent = '*, *::before, *::after { box-sizing: border-box; }'
      clonedDoc.head.appendChild(resetStyle)
      clonedDoc.documentElement.style.colorScheme = 'light'
      clonedDoc.body.style.margin = '0'
      clonedDoc.body.style.backgroundColor = '#ffffff'
      clonedDoc.body.style.color = '#0f172a'
    },
  })

  const imgData = canvas.toDataURL('image/jpeg', 0.95)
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

  pdf.addImage(imgData, 'JPEG', 0, position, imgWidth, imgHeight, undefined, 'FAST')
  heightLeft -= pageHeight

  while (heightLeft > 2) {
    position = heightLeft - imgHeight
    pdf.addPage()
    pdf.addImage(imgData, 'JPEG', 0, position, imgWidth, imgHeight, undefined, 'FAST')
    heightLeft -= pageHeight
  }

  const clientSlug = quote.client.nombre.trim() ? `_${sanitizeFileName(quote.client.nombre)}` : ''
  const fileName = `Cotizacion_${quote.folio}${clientSlug}.pdf`
  pdf.save(fileName)
}
