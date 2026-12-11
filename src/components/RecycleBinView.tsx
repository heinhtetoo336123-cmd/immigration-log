import React, { useState, useEffect, useMemo } from 'react';
import { Trash2, RefreshCw, Search, RotateCcw, Calendar, User, Smartphone, Lock, Eye, EyeOff, X, ShieldAlert } from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { DeletedRecord } from '../types';
import {
  fetchDeletedRecords,
  restoreDeletedRecord,
  permanentlyDeleteDeletedRecord,
  permanentlyDeleteAllDeletedRecords
} from '../lib/firebase';
import { logActivity } from '../utils/activityLogger';

interface RecycleBinViewProps {
  currentUser: any;
  showToast: (msg: string) => void;
  onRestored: (restoredInfo: { item: any; collection: string }) => void;
  onRequestDeleteConfirm: (title: string, itemDetails: any, onConfirm: () => void) => void;
}

const PERMANENT_DELETE_AUTH_KEY = 'HeinHtet@3612';

export const RecycleBinView: React.FC<RecycleBinViewProps> = ({
  currentUser,
  showToast,
  onRestored
}) => {
  const [deletedRecords, setDeletedRecords] = useState<DeletedRecord[]>([]);
  const [searchQuery, setSearchQuery] = useState('');
  const [filterCollection, setFilterCollection] = useState<string>('ALL');
  const [isLoading, setIsLoading] = useState(false);

  // Password-protected permanent delete modal state
  const [permDeleteModal, setPermDeleteModal] = useState<{
    mode: 'SINGLE' | 'BULK';
    record?: DeletedRecord;
    targetIds?: string[];
    label: string;
  } | null>(null);
  const [passwordInput, setPasswordInput] = useState('');
  const [showPasswordText, setShowPasswordText] = useState(false);
  const [passwordError, setPasswordError] = useState('');
  const [isDeletingPerm, setIsDeletingPerm] = useState(false);

  const loadDeleted = async () => {
    setIsLoading(true);
    try {
      const records = await fetchDeletedRecords();
      setDeletedRecords(records || []);
    } catch (e) {
      console.error(e);
    } finally {
      setIsLoading(false);
    }
  };

  useEffect(() => {
    loadDeleted();
  }, []);

  const handleRestore = async (rec: DeletedRecord) => {
    const activeOfficer = currentUser ? `${currentUser.title} ${currentUser.name}` : 'Duty Officer';
    showToast(`🔄 "${rec.title}" အား မူရင်းနေရာသို့ ပြန်လည်ရယူနေပါသည်...`);
    const result = await restoreDeletedRecord(rec.id, activeOfficer);
    if (result) {
      setDeletedRecords(prev => prev.filter(d => d.id !== rec.id));
      onRestored(result);
      showToast(`✓ "${rec.title}" အား အောင်မြင်စွာ မူရင်းစနစ်သို့ ပြန်လည်ရယူပြီးပါပြီ (Restored ✓)`);
    } else {
      showToast('❌ ပြန်လည်ရယူရာတွင် အမှားအယွင်းရှိပါသည်');
    }
  };

  const filteredList = useMemo(() => {
    return deletedRecords.filter(item => {
      if (filterCollection !== 'ALL' && item.originalCollection !== filterCollection) {
        return false;
      }
      if (searchQuery.trim()) {
        const q = searchQuery.toLowerCase().trim();
        const matchTitle = (item.title || '').toLowerCase().includes(q);
        const matchSubtitle = (item.subtitle || '').toLowerCase().includes(q);
        const matchOfficer = (item.deletedBy || '').toLowerCase().includes(q);
        const matchReason = (item.reason || '').toLowerCase().includes(q);
        return matchTitle || matchSubtitle || matchOfficer || matchReason;
      }
      return true;
    });
  }, [deletedRecords, filterCollection, searchQuery]);

  const openSinglePermanentDeleteModal = (rec: DeletedRecord) => {
    setPasswordInput('');
    setShowPasswordText(false);
    setPasswordError('');
    setPermDeleteModal({
      mode: 'SINGLE',
      record: rec,
      label: rec.title || rec.id
    });
  };

  const openBulkPermanentDeleteModal = () => {
    if (filteredList.length === 0) return;
    setPasswordInput('');
    setShowPasswordText(false);
    setPasswordError('');
    setPermDeleteModal({
      mode: 'BULK',
      targetIds: filteredList.map(item => item.id),
      label: `${filteredList.length} Archived Record${filteredList.length > 1 ? 's' : ''}`
    });
  };

  const closePermDeleteModal = () => {
    if (isDeletingPerm) return;
    setPermDeleteModal(null);
    setPasswordInput('');
    setPasswordError('');
    setShowPasswordText(false);
  };

  const handleConfirmPermanentDelete = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!permDeleteModal || isDeletingPerm) return;

    if (passwordInput !== PERMANENT_DELETE_AUTH_KEY) {
      setPasswordError('Invalid password. Permanent deletion denied.');
      return;
    }

    setIsDeletingPerm(true);
    setPasswordError('');
    const activeOfficer = currentUser ? `${currentUser.title || ''} ${currentUser.name || ''}`.trim() : 'Duty Officer';

    try {
      if (permDeleteModal.mode === 'SINGLE' && permDeleteModal.record) {
        const targetRec = permDeleteModal.record;
        const ok = await permanentlyDeleteDeletedRecord(targetRec.id);
        if (ok) {
          setDeletedRecords(prev => prev.filter(d => d.id !== targetRec.id));
          logActivity({
            action: 'DELETE',
            module: 'SYSTEM',
            officerName: activeOfficer || 'Duty Officer',
            targetId: String(targetRec.originalId || targetRec.id),
            details: `Permanently deleted Recycle Bin entry: ${targetRec.title} (${targetRec.originalCollection})`
          });
          showToast(`🗑️ "${targetRec.title}" အား အပြီးတိုင် ဖျက်သိမ်းပြီးပါပြီ (Permanently Deleted)`);
          setPermDeleteModal(null);
          setPasswordInput('');
        } else {
          setPasswordError('Failed to permanently delete record.');
        }
      } else if (permDeleteModal.mode === 'BULK') {
        const ids = permDeleteModal.targetIds || [];
        const ok = await permanentlyDeleteAllDeletedRecords(ids);
        if (ok) {
          const idSet = new Set(ids);
          setDeletedRecords(prev => prev.filter(d => !idSet.has(d.id)));
          logActivity({
            action: 'DELETE',
            module: 'SYSTEM',
            officerName: activeOfficer || 'Duty Officer',
            targetId: 'BULK_RECYCLE_BIN',
            details: `Permanently purged ${ids.length} archived records from Recycle Bin`
          });
          showToast(`🗑️ ရွေးချယ်ထားသော မှတ်တမ်း (${ids.length}) ခုအား အပြီးတိုင် ဖျက်သိမ်းပြီးပါပြီ`);
          setPermDeleteModal(null);
          setPasswordInput('');
        } else {
          setPasswordError('Failed to permanently delete records.');
        }
      }
    } catch (err) {
      console.error('Permanent delete error:', err);
      setPasswordError('An unexpected error occurred during permanent deletion.');
    } finally {
      setIsDeletingPerm(false);
    }
  };

  return (
    <div className="max-w-7xl mx-auto py-8 px-4 space-y-6 select-text no-print">
      {/* Header Banner */}
      <div className="bg-rose-950 text-white p-6 sm:p-8 rounded-3xl shadow-xl border border-rose-800/80 flex flex-col md:flex-row justify-between items-start md:items-center gap-6">
        <div className="flex items-center gap-4">
          <div className="w-14 h-14 rounded-2xl bg-rose-900/80 text-rose-200 flex items-center justify-center shrink-0 border border-rose-700/50 shadow-inner">
            <Trash2 size={32} />
          </div>
          <div>
            <div className="flex items-center gap-2 flex-wrap">
              <h2 className="text-xl sm:text-2xl font-black uppercase tracking-tight text-white">
                Recycle Bin / Soft-Delete Ledger (အမှိုက်ပုံး)
              </h2>
              <span className="bg-rose-900 text-rose-200 px-2.5 py-0.5 rounded-full text-xs font-mono font-bold border border-rose-700">
                {deletedRecords.length} Archived
              </span>
            </div>
            <p className="text-xs text-rose-300 font-medium mt-1">
              ပယ်ဖျက်လိုက်သည့် မှတ်တမ်းများအား ၁၀၀% မပျောက်ပျက်စေရန် အလိုအလျောက် ထိန်းသိမ်းထားပြီး မူရင်းနေရာသို့ အချိန်မရွေး ပြန်လည်ရယူနိုင်ပါသည်။
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          {filteredList.length > 0 && (
            <button
              onClick={openBulkPermanentDeleteModal}
              className="px-4 py-2.5 bg-red-600 hover:bg-red-700 text-white font-black text-xs uppercase tracking-wider rounded-2xl border border-red-500 flex items-center gap-2 transition-all cursor-pointer shadow-md"
            >
              <Trash2 size={14} />
              <span>Permanent Delete All ({filteredList.length})</span>
            </button>
          )}
          <button
            onClick={loadDeleted}
            disabled={isLoading}
            className="px-4 py-2.5 bg-rose-900/60 hover:bg-rose-900 text-white font-black text-xs uppercase tracking-wider rounded-2xl border border-rose-700 flex items-center gap-2 transition-all cursor-pointer shadow-sm"
          >
            <RefreshCw size={14} className={isLoading ? 'animate-spin' : ''} />
            <span>Refresh Bin</span>
          </button>
        </div>
      </div>

      {/* Control Toolbar */}
      <div className="bg-white dark:bg-slate-900 p-4 rounded-2xl shadow-md border border-slate-200 dark:border-slate-800 flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-4">
        {/* Search Field */}
        <div className="relative flex-1">
          <Search size={16} className="absolute left-3.5 top-3.5 text-slate-400" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Search by passport, name, officer name, or reason..."
            className="w-full pl-10 pr-4 py-2.5 rounded-xl bg-slate-50 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 text-xs font-semibold focus:outline-none focus:ring-2 focus:ring-rose-500"
          />
        </div>

        {/* Collection Filter Bar */}
        <div className="flex items-center gap-1.5 overflow-x-auto pb-1 sm:pb-0">
          {[
            { id: 'ALL', label: 'All Items' },
            { id: 'records', label: 'Flight Logs (FFE)' },
            { id: 'masterData', label: 'Master DB' },
            { id: 'watchList', label: 'WatchList' },
            { id: 'dossierHistory', label: 'Dossiers' },
          ].map((cat) => (
            <button
              key={cat.id}
              onClick={() => setFilterCollection(cat.id)}
              className={`px-3 py-1.5 text-xs font-extrabold rounded-xl transition-all cursor-pointer whitespace-nowrap ${
                filterCollection === cat.id
                  ? 'bg-rose-600 text-white shadow-sm'
                  : 'bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-400 hover:bg-slate-200'
              }`}
            >
              {cat.label}
            </button>
          ))}
        </div>
      </div>

      {/* Deleted Items List */}
      <div className="space-y-3">
        {filteredList.length === 0 ? (
          <div className="p-12 text-center bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-3xl space-y-3">
            <Trash2 size={40} className="mx-auto text-slate-300 dark:text-slate-700" />
            <div className="text-sm font-black text-slate-500 dark:text-slate-400 uppercase">
              No soft-deleted records found in Recycle Bin
            </div>
            <p className="text-xs text-slate-400 max-w-sm mx-auto">
              ပယ်ဖျက်ထားသော မှတ်တမ်းများ မရှိသေးပါ သို့မဟုတ် ရွေးချယ်ထားသော Filter ဖြင့် ကိုက်ညီသည့် ဒေတာ မတွေ့ရှိပါ။
            </p>
          </div>
        ) : (
          filteredList.map((item) => (
            <motion.div
              key={item.id}
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 hover:border-rose-300 dark:hover:border-rose-800 p-4 sm:p-5 rounded-2xl shadow-sm transition-all flex flex-col md:flex-row items-start md:items-center justify-between gap-4"
            >
              <div className="space-y-1.5 flex-1 min-w-0">
                <div className="flex items-center gap-2 flex-wrap">
                  <span className="px-2 py-0.5 rounded text-[9px] font-black uppercase bg-rose-100 text-rose-800 dark:bg-rose-950 dark:text-rose-200 border border-rose-300 dark:border-rose-800">
                    {item.originalCollection}
                  </span>
                  <h4 className="text-sm font-black text-slate-900 dark:text-white uppercase truncate">
                    {item.title}
                  </h4>
                </div>

                {item.subtitle && (
                  <div className="text-xs font-semibold text-slate-600 dark:text-slate-400 font-mono">
                    {item.subtitle}
                  </div>
                )}

                <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-[11px] font-bold text-slate-500 dark:text-slate-400 pt-1">
                  <span className="flex items-center gap-1">
                    <Calendar size={12} className="text-rose-500" />
                    <span>Deleted At: {new Date(item.deletedAt).toLocaleString()}</span>
                  </span>
                  <span className="flex items-center gap-1">
                    <User size={12} className="text-indigo-500" />
                    <span>Deleted By: {item.deletedBy} {item.deletedByRole ? `(${item.deletedByRole})` : ''}</span>
                  </span>
                  {item.reason && (
                    <span className="bg-slate-100 dark:bg-slate-800 px-2 py-0.5 rounded text-[10px] text-slate-700 dark:text-slate-300 italic">
                      Reason: {item.reason}
                    </span>
                  )}
                  {item.deviceId && (
                    <span className="flex items-center gap-1 text-[10px] font-mono">
                      <Smartphone size={11} /> {item.deviceId}
                    </span>
                  )}
                </div>
              </div>

              {/* Actions: Restore & Password-Protected Permanent Delete */}
              <div className="shrink-0 w-full md:w-auto flex flex-col sm:flex-row items-stretch sm:items-center justify-end gap-2">
                <button
                  onClick={() => handleRestore(item)}
                  className="px-4 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-black text-xs uppercase tracking-wider shadow-md transition-all flex items-center justify-center gap-2 cursor-pointer active:scale-95"
                >
                  <RotateCcw size={15} />
                  <span>Restore Record</span>
                </button>
                <button
                  onClick={() => openSinglePermanentDeleteModal(item)}
                  className="px-4 py-2.5 rounded-xl bg-red-600 hover:bg-red-700 text-white font-black text-xs uppercase tracking-wider shadow-md transition-all flex items-center justify-center gap-2 cursor-pointer active:scale-95"
                >
                  <Trash2 size={15} />
                  <span>Permanent Delete</span>
                </button>
              </div>
            </motion.div>
          ))
        )}
      </div>

      {/* Password-Protected Permanent Delete Modal (Password never displayed on UI) */}
      <AnimatePresence>
        {permDeleteModal && (
          <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-black/70 backdrop-blur-sm no-print">
            <motion.div
              initial={{ opacity: 0, scale: 0.94, y: 12 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.94, y: 12 }}
              className="bg-white dark:bg-slate-900 rounded-3xl w-full max-w-md shadow-2xl border-2 border-red-600 overflow-hidden"
            >
              <div className="bg-red-700 p-5 text-white flex items-center justify-between gap-3">
                <div className="flex items-center gap-3">
                  <div className="w-10 h-10 rounded-xl bg-white/15 flex items-center justify-center shrink-0">
                    <ShieldAlert size={22} />
                  </div>
                  <div>
                    <h3 className="text-sm font-black uppercase tracking-wider">
                      Permanent Delete Authorization
                    </h3>
                    <p className="text-[11px] text-red-100 font-semibold mt-0.5">
                      အပြီးတိုင် ဖျက်သိမ်းမှု အတည်ပြုခြင်း (ပြန်လည်ရယူနိုင်မည် မဟုတ်ပါ)
                    </p>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={closePermDeleteModal}
                  className="p-1.5 rounded-lg hover:bg-white/15 text-white/80 hover:text-white transition-colors cursor-pointer"
                >
                  <X size={18} />
                </button>
              </div>

              <form onSubmit={handleConfirmPermanentDelete} className="p-6 space-y-5">
                <div className="p-3.5 rounded-2xl bg-red-50 dark:bg-red-950/30 border border-red-200 dark:border-red-800/60 space-y-1">
                  <span className="text-[10px] font-black uppercase tracking-wider text-red-600 dark:text-red-400 block">
                    Target For Permanent Removal
                  </span>
                  <div className="text-xs font-black text-slate-900 dark:text-white break-words">
                    {permDeleteModal.label}
                  </div>
                  <p className="text-[11px] text-red-700 dark:text-red-300 font-semibold pt-1">
                    ဤလုပ်ဆောင်ချက်သည် Recycle Bin မှ ဒေတာအား အပြီးတိုင် ဖျက်ပစ်မည်ဖြစ်ပြီး ပြန်လည်ရယူ၍ မရနိုင်ပါ။
                  </p>
                </div>

                <div className="space-y-2">
                  <label className="block text-[11px] font-black uppercase tracking-wider text-slate-700 dark:text-slate-300 flex items-center gap-1.5">
                    <Lock size={13} className="text-red-600" />
                    <span>Enter Security Password</span>
                  </label>
                  <div className="relative">
                    <input
                      type={showPasswordText ? 'text' : 'password'}
                      autoFocus
                      autoComplete="new-password"
                      value={passwordInput}
                      onChange={(e) => {
                        setPasswordInput(e.target.value);
                        if (passwordError) setPasswordError('');
                      }}
                      placeholder="Enter authorization password..."
                      className="w-full pr-10 pl-3.5 py-2.5 rounded-xl border-2 border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-sm font-bold text-slate-900 dark:text-white focus:border-red-600 focus:bg-white dark:focus:bg-slate-800 focus:outline-none transition-all"
                    />
                    <button
                      type="button"
                      onClick={() => setShowPasswordText(prev => !prev)}
                      className="absolute right-3 top-2.5 text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 cursor-pointer"
                      tabIndex={-1}
                    >
                      {showPasswordText ? <EyeOff size={16} /> : <Eye size={16} />}
                    </button>
                  </div>
                  {passwordError && (
                    <p className="text-xs font-bold text-red-600 dark:text-red-400">
                      {passwordError}
                    </p>
                  )}
                </div>

                <div className="flex items-center justify-end gap-2.5 pt-2">
                  <button
                    type="button"
                    onClick={closePermDeleteModal}
                    disabled={isDeletingPerm}
                    className="px-4 py-2.5 rounded-xl bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 font-black text-xs uppercase tracking-wider transition-all cursor-pointer"
                  >
                    Cancel
                  </button>
                  <button
                    type="submit"
                    disabled={isDeletingPerm || !passwordInput}
                    className="px-5 py-2.5 rounded-xl bg-red-600 hover:bg-red-700 disabled:opacity-50 text-white font-black text-xs uppercase tracking-wider shadow-md flex items-center gap-2 transition-all cursor-pointer"
                  >
                    <Trash2 size={14} />
                    <span>{isDeletingPerm ? 'Deleting...' : 'Confirm Permanent Delete'}</span>
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};
