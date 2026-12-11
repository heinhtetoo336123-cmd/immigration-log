import React from 'react';
import { Printer, Share2, Download, X, Loader2, AlertCircle } from 'lucide-react';
import { IosFallbackState } from '../lib/printUtils';

interface IosPwaPrintFallbackModalProps {
  state: IosFallbackState;
  onClose: () => void;
  showToast: (msg: string) => void;
}

export const IosPwaPrintFallbackModal: React.FC<IosPwaPrintFallbackModalProps> = ({
  state,
  onClose,
  showToast
}) => {
  if (!state.open) return null;

  const handleShareAirPrint = async () => {
    if (!state.pdfBlob) return;
    try {
      const pdfFile = new File([state.pdfBlob], state.filename, {
        type: 'application/pdf'
      });

      if (
        typeof navigator !== 'undefined' &&
        navigator.canShare &&
        navigator.canShare({ files: [pdfFile] })
      ) {
        await navigator.share({
          title: state.title,
          files: [pdfFile]
        });
        showToast('Print / Share sheet opened');
      } else {
        handleDownloadPdf();
      }
    } catch (err: any) {
      if (err?.name === 'AbortError') return;
      console.warn('Share PDF error:', err);
      handleDownloadPdf();
    }
  };

  const handleDownloadPdf = () => {
    if (!state.pdfBlob) return;
    const url = URL.createObjectURL(state.pdfBlob);
    const a = document.createElement('a');
    a.href = url;
    a.download = state.filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    showToast('PDF downloaded');
  };

  return (
    <div className="fixed inset-0 z-[120] flex items-center justify-center p-4 bg-slate-900/75 backdrop-blur-sm no-print">
      <div className="bg-white rounded-3xl w-full max-w-md shadow-2xl border border-slate-200 overflow-hidden">
        <div className="bg-indigo-950 p-5 text-white flex items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-white/10 flex items-center justify-center shrink-0">
              <Printer size={20} />
            </div>
            <div>
              <h3 className="text-sm font-black uppercase tracking-wide">
                iOS PWA Print &amp; AirPrint PDF
              </h3>
              <p className="text-[11px] text-indigo-200 font-semibold mt-0.5 truncate max-w-[240px]">
                {state.title}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg hover:bg-white/15 text-white/80 hover:text-white transition-colors cursor-pointer"
          >
            <X size={18} />
          </button>
        </div>

        <div className="p-6 space-y-5">
          {state.isGenerating ? (
            <div className="py-8 flex flex-col items-center justify-center text-center space-y-3">
              <Loader2 size={32} className="text-indigo-600 animate-spin" />
              <div className="text-xs font-black uppercase tracking-wider text-slate-700">
                Preparing Printable A4 PDF...
              </div>
              <p className="text-[11px] text-slate-500">
                iOS Home-Screen PWA အတွက် AirPrint / PDF ဖိုင်အဖြစ် ပြင်ဆင်နေပါသည်။
              </p>
            </div>
          ) : state.error ? (
            <div className="p-4 rounded-2xl bg-red-50 border border-red-200 flex items-start gap-3 text-red-700 text-xs font-semibold">
              <AlertCircle size={18} className="shrink-0 mt-0.5" />
              <div>{state.error}</div>
            </div>
          ) : (
            <>
              <div className="p-3.5 rounded-2xl bg-indigo-50/70 border border-indigo-200 text-xs text-indigo-950 space-y-1">
                <div className="font-black uppercase text-[10px] tracking-wider text-indigo-700">
                  Printable A4 PDF Ready
                </div>
                <p className="text-[11px] font-medium leading-relaxed">
                  အောက်ပါ <span className="font-black">Print via AirPrint / Share</span> ခလုတ်ကို နှိပ်ပြီး iOS Share Menu မှ <span className="font-black">Print</span> ကို ရွေးချယ်၍ ပရင့်ထုတ်နိုင်ပါသည်။
                </p>
              </div>

              <div className="space-y-2.5">
                <button
                  type="button"
                  onClick={handleShareAirPrint}
                  className="w-full py-3.5 px-4 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white font-black text-xs uppercase tracking-wider shadow-lg flex items-center justify-center gap-2 transition-all cursor-pointer active:scale-95"
                >
                  <Share2 size={16} />
                  <span>Print via AirPrint / Share PDF</span>
                </button>
                <button
                  type="button"
                  onClick={handleDownloadPdf}
                  className="w-full py-3 px-4 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-800 font-black text-xs uppercase tracking-wider flex items-center justify-center gap-2 transition-all cursor-pointer"
                >
                  <Download size={15} />
                  <span>Save / Download PDF</span>
                </button>
              </div>
            </>
          )}
        </div>
      </div>
    </div>
  );
};
