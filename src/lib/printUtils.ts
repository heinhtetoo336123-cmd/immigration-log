import { jsPDF } from 'jspdf';
import html2canvas from 'html2canvas';

export const isIosDevice = (): boolean => {
  if (typeof navigator === 'undefined') return false;
  const ua = navigator.userAgent || '';
  return (
    /iPad|iPhone|iPod/i.test(ua) ||
    (navigator.platform === 'MacIntel' && (navigator.maxTouchPoints || 0) > 1)
  );
};

export const isStandalonePwa = (): boolean => {
  if (typeof window === 'undefined') return false;
  const nav = window.navigator as Navigator & { standalone?: boolean };
  return (
    nav.standalone === true ||
    Boolean(window.matchMedia && window.matchMedia('(display-mode: standalone)').matches)
  );
};

const oklchToRgb = (l: number, c: number, h: number, alpha?: number): string => {
  const hRad = (h * Math.PI) / 180;
  const a = c * Math.cos(hRad);
  const b = c * Math.sin(hRad);

  const l_ = l + 0.3963377774 * a + 0.2158037573 * b;
  const m_ = l - 0.1055613458 * a - 0.0638541728 * b;
  const s_ = l - 0.0894841775 * a - 1.2914855480 * b;

  const l3 = l_ * l_ * l_;
  const m3 = m_ * m_ * m_;
  const s3 = s_ * s_ * s_;

  const rLinear = +4.0767416621 * l3 - 3.3077115913 * m3 + 0.2309699292 * s3;
  const gLinear = -1.2684380046 * l3 + 2.6097574011 * m3 - 0.3413193965 * s3;
  const bLinear = -0.0041960863 * l3 - 0.7034186147 * m3 + 1.7076147010 * s3;

  const convertComponent = (val: number) => {
    const clamped = Math.max(0, Math.min(1, val));
    const res =
      clamped <= 0.0031308 ? 12.92 * clamped : 1.055 * Math.pow(clamped, 1 / 2.4) - 0.055;
    return Math.round(res * 255);
  };

  const r = convertComponent(rLinear);
  const g = convertComponent(gLinear);
  const bl = convertComponent(bLinear);
  return alpha !== undefined ? `rgba(${r}, ${g}, ${bl}, ${alpha})` : `rgb(${r}, ${g}, ${bl})`;
};

const oklabToRgb = (l: number, aVal: number, bVal: number, alpha?: number): string => {
  const l_ = l + 0.3963377774 * aVal + 0.2158037573 * bVal;
  const m_ = l - 0.1055613458 * aVal - 0.0638541728 * bVal;
  const s_ = l - 0.0894841775 * aVal - 1.2914855480 * bVal;

  const l3 = l_ * l_ * l_;
  const m3 = m_ * m_ * m_;
  const s3 = s_ * s_ * s_;

  const rLinear = +4.0767416621 * l3 - 3.3077115913 * m3 + 0.2309699292 * s3;
  const gLinear = -1.2684380046 * l3 + 2.6097574011 * m3 - 0.3413193965 * s3;
  const bLinear = -0.0041960863 * l3 - 0.7034186147 * m3 + 1.7076147010 * s3;

  const convertComponent = (val: number) => {
    const clamped = Math.max(0, Math.min(1, val));
    const res =
      clamped <= 0.0031308 ? 12.92 * clamped : 1.055 * Math.pow(clamped, 1 / 2.4) - 0.055;
    return Math.round(res * 255);
  };

  const r = convertComponent(rLinear);
  const g = convertComponent(gLinear);
  const bl = convertComponent(bLinear);
  return alpha !== undefined ? `rgba(${r}, ${g}, ${bl}, ${alpha})` : `rgb(${r}, ${g}, ${bl})`;
};

export const sanitizeModernCssColors = (cssText: string): string => {
  if (typeof cssText !== 'string') return cssText;
  if (
    !cssText.includes('oklch') &&
    !cssText.includes('oklab') &&
    !cssText.includes('color-mix')
  ) {
    return cssText;
  }

  const oklchRegex = /oklch\(\s*([\d.%-]+)\s+([\d.%-]+)\s+([\d.%-]+)(?:\s*\/\s*([\d.%-]+))?\s*\)/gi;
  const oklabRegex = /oklab\(\s*([\d.%-]+)\s+([\d.%-]+)\s+([\d.%-]+)(?:\s*\/\s*([\d.%-]+))?\s*\)/gi;

  let res = cssText.replace(oklchRegex, (_m, lStr, cStr, hStr, aStr) => {
    try {
      let l = parseFloat(lStr);
      if (lStr.includes('%')) l /= 100;
      let c = parseFloat(cStr);
      if (cStr.includes('%')) c /= 100;
      let h = parseFloat(hStr);
      if (hStr.includes('%')) h = (h / 100) * 360;
      let alpha: number | undefined;
      if (aStr) {
        alpha = parseFloat(aStr);
        if (aStr.includes('%')) alpha /= 100;
      }
      return oklchToRgb(l, c, h, alpha);
    } catch {
      return 'rgb(15, 23, 42)';
    }
  });

  res = res.replace(oklabRegex, (_m, lStr, aValStr, bValStr, aStr) => {
    try {
      let l = parseFloat(lStr);
      if (lStr.includes('%')) l /= 100;
      let aVal = parseFloat(aValStr);
      if (aValStr.includes('%')) aVal /= 100;
      let bVal = parseFloat(bValStr);
      if (bValStr.includes('%')) bVal /= 100;
      let alpha: number | undefined;
      if (aStr) {
        alpha = parseFloat(aStr);
        if (aStr.includes('%')) alpha /= 100;
      }
      return oklabToRgb(l, aVal, bVal, alpha);
    } catch {
      return 'rgb(241, 245, 249)';
    }
  });

  res = res.replace(/color-mix\([^)]+\)/gi, 'rgba(0, 0, 0, 0.06)');
  res = res.replace(/oklab\([^)]+\)/gi, 'rgb(241, 245, 249)');
  res = res.replace(/oklch\([^)]+\)/gi, 'rgb(75, 85, 99)');
  return res;
};

export interface IosFallbackState {
  open: boolean;
  title: string;
  filename: string;
  isGenerating: boolean;
  pdfBlob: Blob | null;
  error: string | null;
}

export const generatePdfBlobFromTarget = async (opts: {
  element: HTMLElement;
  pageElements?: HTMLElement[];
  isLandscape?: boolean;
}): Promise<Blob> => {
  const { element, pageElements, isLandscape = false } = opts;

  const styleBackups: { el: HTMLStyleElement; content: string }[] = [];
  const styles = Array.from(document.querySelectorAll('style'));
  styles.forEach((styleEl) => {
    if (
      styleEl.textContent &&
      (styleEl.textContent.includes('oklch') ||
        styleEl.textContent.includes('oklab') ||
        styleEl.textContent.includes('color-mix'))
    ) {
      styleBackups.push({ el: styleEl, content: styleEl.textContent });
      styleEl.textContent = sanitizeModernCssColors(styleEl.textContent);
    }
  });

  try {
    await new Promise((r) => setTimeout(r, 120));

    const orientation = isLandscape ? 'landscape' : 'portrait';
    const pdfWidthMm = isLandscape ? 297 : 210;
    const pdfHeightMm = isLandscape ? 210 : 297;

    const doc = new jsPDF({
      orientation,
      unit: 'mm',
      format: 'a4',
      compress: true
    });

    if (pageElements && pageElements.length > 0) {
      for (let i = 0; i < pageElements.length; i++) {
        const pageEl = pageElements[i];
        const canvas = await html2canvas(pageEl, {
          scale: 1.75,
          useCORS: true,
          logging: false,
          backgroundColor: '#ffffff',
          onclone: (clonedDoc) => {
            Array.from(clonedDoc.querySelectorAll('style')).forEach((s) => {
              if (s.textContent) s.textContent = sanitizeModernCssColors(s.textContent);
            });
          }
        });

        const imgData = canvas.toDataURL('image/jpeg', 0.94);
        if (i > 0) doc.addPage('a4', orientation);
        doc.addImage(imgData, 'JPEG', 0, 0, pdfWidthMm, pdfHeightMm, undefined, 'FAST');
      }
      return doc.output('blob');
    }

    // Clone into fixed unscaled A4 container for clean capture
    const widthMm = isLandscape ? '297mm' : '210mm';
    const widthPx = isLandscape ? 1123 : 794;

    const cloneWrapper = document.createElement('div');
    cloneWrapper.style.position = 'fixed';
    cloneWrapper.style.left = '-10000px';
    cloneWrapper.style.top = '0px';
    cloneWrapper.style.width = widthMm;
    cloneWrapper.style.backgroundColor = '#ffffff';
    cloneWrapper.style.zIndex = '-1';
    cloneWrapper.style.pointerEvents = 'none';

    const clonedNode = element.cloneNode(true) as HTMLElement;
    clonedNode.removeAttribute('id');
    clonedNode.classList.remove('hidden');
    clonedNode.style.display = 'block';
    clonedNode.style.visibility = 'visible';
    clonedNode.style.transform = 'none';
    clonedNode.style.margin = '0';
    clonedNode.style.width = widthMm;
    clonedNode.style.minWidth = widthMm;
    clonedNode.style.backgroundColor = '#ffffff';
    clonedNode.style.color = '#000000';
    clonedNode.style.boxShadow = 'none';

    Array.from(clonedNode.querySelectorAll('*')).forEach((el) => {
      const htmlEl = el as HTMLElement;
      if (htmlEl.style?.cssText) {
        htmlEl.style.cssText = sanitizeModernCssColors(htmlEl.style.cssText);
      }
    });

    cloneWrapper.appendChild(clonedNode);
    document.body.appendChild(cloneWrapper);

    try {
      await new Promise((r) => setTimeout(r, 120));

      const canvas = await html2canvas(clonedNode, {
        scale: 1.75,
        useCORS: true,
        allowTaint: true,
        backgroundColor: '#ffffff',
        logging: false,
        windowWidth: widthPx,
        windowHeight: clonedNode.scrollHeight + 40,
        onclone: (clonedDoc) => {
          Array.from(clonedDoc.querySelectorAll('style')).forEach((s) => {
            if (s.textContent) s.textContent = sanitizeModernCssColors(s.textContent);
          });
        }
      });

      const imgWidth = pdfWidthMm;
      const imgHeight = (canvas.height * imgWidth) / canvas.width;
      const imgData = canvas.toDataURL('image/jpeg', 0.94);

      let heightLeft = imgHeight;
      let position = 0;
      doc.addImage(imgData, 'JPEG', 0, position, imgWidth, imgHeight, undefined, 'FAST');
      heightLeft -= pdfHeightMm;

      while (heightLeft > 2) {
        position -= pdfHeightMm;
        doc.addPage('a4', orientation);
        doc.addImage(imgData, 'JPEG', 0, position, imgWidth, imgHeight, undefined, 'FAST');
        heightLeft -= pdfHeightMm;
      }

      return doc.output('blob');
    } finally {
      if (cloneWrapper.parentNode) {
        cloneWrapper.parentNode.removeChild(cloneWrapper);
      }
    }
  } finally {
    styleBackups.forEach(({ el, content }) => {
      el.textContent = content;
    });
  }
};

export interface TriggerSyncPrintOptions {
  element: HTMLElement | null;
  pageElements?: HTMLElement[];
  isLandscape?: boolean;
  pageMargin?: string;
  sourceTag: string;
  title: string;
  filename: string;
  onMissingElement?: () => void;
  onFallbackStart?: (info: { title: string; filename: string }) => void;
  onFallbackSuccess?: (blob: Blob, info: { title: string; filename: string }) => void;
  onFallbackError?: (err: unknown) => void;
}

/**
 * 100% synchronous window.print() invoker for desktop & iOS Safari,
 * with automatic A4 PDF + AirPrint Share Sheet fallback when iOS Standalone PWA
 * silently drops window.print() without firing `beforeprint`.
 */
export const triggerSynchronousPrint = (opts: TriggerSyncPrintOptions): void => {
  const {
    element,
    pageElements,
    isLandscape = false,
    pageMargin = '0.4in',
    sourceTag,
    title,
    filename,
    onMissingElement,
    onFallbackStart,
    onFallbackSuccess,
    onFallbackError
  } = opts;

  if (!element) {
    if (onMissingElement) onMissingElement();
    return;
  }

  let printArea = document.getElementById('temp-print-area');
  if (!printArea) {
    printArea = document.createElement('div');
    printArea.id = 'temp-print-area';
    document.body.appendChild(printArea);
  }

  printArea.innerHTML = '';
  printArea.className = '';
  printArea.dataset.source = sourceTag;

  const styleEl = document.createElement('style');
  styleEl.innerHTML = `
    @media print {
      @page { size: A4 ${isLandscape ? 'landscape' : 'portrait'}; margin: ${pageMargin}; }
      html, body, #root { height: auto !important; min-height: 0 !important; max-width: none !important; overflow: visible !important; }
      body > :not(#temp-print-area), .no-print { display: none !important; }
      #temp-print-area { display: block !important; visibility: visible !important; width: 100% !important; background: #ffffff !important; color: #000000 !important; }
      #temp-print-area > div { transform: none !important; width: 100% !important; min-width: 0 !important; min-height: auto !important; box-shadow: none !important; border: none !important; }
      .print-page-break { page-break-before: always !important; break-before: page !important; }
      table { page-break-inside: auto !important; width: 100% !important; border-collapse: collapse !important; }
      thead { display: table-header-group !important; }
      tr, td, th { page-break-inside: avoid !important; }
    }
  `;

  const clone = element.cloneNode(true) as HTMLElement;
  clone.removeAttribute('id');
  clone.classList.remove('hidden');
  clone.style.display = 'block';
  clone.style.visibility = 'visible';
  clone.style.transform = 'none';
  clone.style.margin = '0';
  clone.style.boxShadow = 'none';
  clone.style.minHeight = 'auto';

  printArea.appendChild(styleEl);
  printArea.appendChild(clone);

  let didPrintDialogOpen = false;
  let fallbackTimer: number | null = null;

  const cleanup = () => {
    const area = document.getElementById('temp-print-area');
    if (area && area.dataset.source === sourceTag) {
      area.innerHTML = '';
      area.className = '';
      delete area.dataset.source;
    }
    window.removeEventListener('beforeprint', onBeforePrint);
    window.removeEventListener('afterprint', onAfterPrint);
    document.removeEventListener('visibilitychange', onVisibilityChange);
  };

  const onBeforePrint = () => {
    didPrintDialogOpen = true;
    if (fallbackTimer !== null) {
      window.clearTimeout(fallbackTimer);
      fallbackTimer = null;
    }
  };

  const onAfterPrint = () => {
    if (fallbackTimer !== null) {
      window.clearTimeout(fallbackTimer);
      fallbackTimer = null;
    }
    cleanup();
  };

  const onVisibilityChange = () => {
    if (document.visibilityState === 'hidden') {
      didPrintDialogOpen = true;
      if (fallbackTimer !== null) {
        window.clearTimeout(fallbackTimer);
        fallbackTimer = null;
      }
    }
  };

  window.addEventListener('beforeprint', onBeforePrint);
  window.addEventListener('afterprint', onAfterPrint);
  document.addEventListener('visibilitychange', onVisibilityChange);

  // On iOS Standalone Home-Screen WebApps, window.print() is frequently a no-op
  // (beforeprint never fires and visibility never changes). Arm an automatic A4 PDF
  // + AirPrint Share Sheet fallback if window.print() was silently ignored.
  const shouldMonitorIosStandalone = isIosDevice() && isStandalonePwa();
  if (shouldMonitorIosStandalone && onFallbackStart && onFallbackSuccess) {
    fallbackTimer = window.setTimeout(async () => {
      if (didPrintDialogOpen || document.visibilityState === 'hidden') {
        return;
      }
      cleanup();
      onFallbackStart({ title, filename });
      try {
        const blob = await generatePdfBlobFromTarget({
          element,
          pageElements,
          isLandscape
        });
        onFallbackSuccess(blob, { title, filename });
      } catch (err) {
        if (onFallbackError) onFallbackError(err);
      }
    }, 450);
  }

  // Call window.print() 100% synchronously inside the tap gesture
  try {
    window.print();
  } catch (err) {
    console.warn('Synchronous window.print() error:', err);
    if (onFallbackStart && onFallbackSuccess) {
      cleanup();
      onFallbackStart({ title, filename });
      generatePdfBlobFromTarget({ element, pageElements, isLandscape })
        .then((blob) => onFallbackSuccess(blob, { title, filename }))
        .catch((pdfErr) => onFallbackError && onFallbackError(pdfErr));
    }
  }
};
