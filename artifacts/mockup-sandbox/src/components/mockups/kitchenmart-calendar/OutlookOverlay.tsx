import React, { useState, useMemo, useRef, useEffect } from 'react';
import {
  Search, Map, Filter, Clock, X, RefreshCw, Mail, Calendar as CalendarIcon,
  Users, ChevronDown, ChevronLeft, ChevronRight, Send, Save, MapPin,
  AlignLeft, User, Type
} from 'lucide-react';

// --- Types ---
type SlotStatus =
  | 'empty'
  | 'open'
  | 'initialAppt'
  | 'booked'
  | 'dayOff'
  | 'closed'
  | 'holiday'
  | 'canceled'
  | 'showroom'
  | 'atVendor';

interface Rep {
  id: string;
  name: string;
  territory: string;
  zip: string;
}

interface SlotData {
  id: string;
  repId: string;
  time: string;
  day: string; // e.g., 'Monday', 'Tuesday'
  status: SlotStatus;
  calendarId?: string;
  title?: string;
  recipients?: string[];
  location?: string;
  notes?: string;
  startTime?: string;
  endTime?: string;
}

// --- Status Model ---
const STATUS_META: Record<Exclude<SlotStatus, 'empty'>, { label: string; bg: string; border: string; text: string }> = {
  open: { label: 'Open / Available', bg: '#ff6b35', border: '#e85a25', text: '#ffffff' },
  initialAppt: { label: 'Initial Appointment', bg: '#38bdf8', border: '#0284c7', text: '#0f172a' },
  booked: { label: 'Booked', bg: '#22c55e', border: '#16a34a', text: '#052e16' },
  dayOff: { label: 'Day Off', bg: '#4b5563', border: '#374151', text: '#f1f5f9' },
  closed: { label: 'Closed', bg: '#ef4444', border: '#b91c1c', text: '#ffffff' },
  holiday: { label: 'Holiday', bg: '#1e3a8a', border: '#16276b', text: '#dbeafe' },
  canceled: { label: 'Canceled', bg: '#7f1d1d', border: '#5c1414', text: '#fecaca' },
  showroom: { label: 'Showroom', bg: '#115e59', border: '#0b3d3a', text: '#ccfbf1' },
  atVendor: { label: 'At Vendor', bg: '#7c3aed', border: '#5b21b6', text: '#ffffff' },
};

const STATUS_ORDER = Object.keys(STATUS_META) as Exclude<SlotStatus, 'empty'>[];

// --- Mock Data ---
const REPS: Rep[] = [
  { id: '1', name: 'Mike R.', territory: 'NWD', zip: '331' },
  { id: '2', name: 'Sarah L.', territory: 'SWD', zip: '332' },
  { id: '3', name: 'Dave C.', territory: 'NED', zip: '333' },
  { id: '4', name: 'Jessica M.', territory: 'SED', zip: '334' },
  { id: '5', name: 'Tom H.', territory: 'CEN', zip: '335' },
  { id: '6', name: 'Rachel B.', territory: 'NWD', zip: '331' },
  { id: '7', name: 'Kevin W.', territory: 'SWD', zip: '332' },
  { id: '8', name: 'Amanda P.', territory: 'NED', zip: '333' },
  { id: '9', name: 'Brian S.', territory: 'SED', zip: '334' },
  { id: '10', name: 'John D.', territory: 'CEN', zip: '335' },
];

const TIMES = [
  '08:00 AM', '08:30 AM', '09:00 AM', '09:30 AM',
  '10:00 AM', '10:30 AM', '11:00 AM', '11:30 AM',
  '12:00 PM', '12:30 PM', '01:00 PM', '01:30 PM',
  '02:00 PM', '02:30 PM', '03:00 PM', '03:30 PM',
  '04:00 PM', '04:30 PM', '05:00 PM', '05:30 PM'
];

const DAYS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday'];

// Static reference week (Monday) so the mock date picker has something to anchor to.
const WEEK_START = new Date(2026, 6, 13); // Monday, July 13, 2026

function dayToDate(day: string): Date {
  const offset = DAYS.indexOf(day);
  const d = new Date(WEEK_START.getTime());
  d.setDate(d.getDate() + Math.max(offset, 0));
  return d;
}

function fmtDate(d: Date): string {
  return d.toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric', year: 'numeric' });
}

function addMinutesToTimeLabel(label: string, minutes: number): string {
  const idx = TIMES.indexOf(label);
  if (idx === -1) return label;
  const step = Math.round(minutes / 30);
  const next = TIMES[Math.min(TIMES.length - 1, Math.max(0, idx + step))];
  return next;
}

// Generate initial mock schedule
const generateInitialSlots = (): Record<string, SlotData> => {
  const slots: Record<string, SlotData> = {};

  REPS.forEach(rep => {
    DAYS.forEach(day => {
      TIMES.forEach(time => {
        const id = `${rep.id}-${day}-${time}`;

        // Randomize status for a realistic look
        let status: SlotStatus = 'empty';
        const rand = Math.random();

        if (rand > 0.88) status = 'booked';
        else if (rand > 0.78) status = 'initialAppt';
        else if (rand > 0.7) status = 'open';
        else if (rand > 0.67) status = 'dayOff';
        else if (rand > 0.65) status = 'showroom';
        else if (rand > 0.63) status = 'atVendor';

        slots[id] = { id, repId: rep.id, time, day, status };
      });
    });
  });
  return slots;
};

// --- Small building blocks ---

function Legend({ compact = false }: { compact?: boolean }) {
  return (
    <div className={`flex flex-wrap items-center gap-x-3 gap-y-1.5 ${compact ? 'max-w-md justify-end' : ''}`}>
      {STATUS_ORDER.map(key => {
        const meta = STATUS_META[key];
        return (
          <div key={key} className="flex items-center gap-1.5">
            <div
              className="w-2.5 h-2.5 rounded-sm shrink-0"
              style={{ backgroundColor: meta.bg, boxShadow: `0 0 6px ${meta.bg}80` }}
            ></div>
            <span className="text-[10px] font-medium text-slate-300 whitespace-nowrap">{meta.label}</span>
          </div>
        );
      })}
    </div>
  );
}

function DatePicker({ value, onChange }: { value: Date; onChange: (d: Date) => void }) {
  const [open, setOpen] = useState(false);
  const [cursor, setCursor] = useState(new Date(value.getFullYear(), value.getMonth(), 1));
  const ref = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const handler = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) setOpen(false);
    };
    document.addEventListener('mousedown', handler);
    return () => document.removeEventListener('mousedown', handler);
  }, []);

  const firstDay = new Date(cursor.getFullYear(), cursor.getMonth(), 1);
  const startWeekday = firstDay.getDay();
  const daysInMonth = new Date(cursor.getFullYear(), cursor.getMonth() + 1, 0).getDate();
  const cells: (number | null)[] = [...Array(startWeekday).fill(null), ...Array.from({ length: daysInMonth }, (_, i) => i + 1)];

  return (
    <div className="relative" ref={ref}>
      <button
        type="button"
        onClick={() => setOpen(o => !o)}
        className="flex items-center gap-2 bg-[#0f1722] border border-[#2a3441] rounded px-3 py-1.5 text-sm text-white hover:border-[#38bdf8] transition-colors w-full justify-between"
      >
        <span className="flex items-center gap-2"><CalendarIcon size={13} className="text-slate-400" /> {fmtDate(value)}</span>
        <ChevronDown size={12} className="text-slate-400" />
      </button>
      {open && (
        <div className="absolute z-50 top-full mt-1 left-0 bg-[#151e2b] border border-[#2a3441] rounded-md shadow-2xl p-3 w-64">
          <div className="flex items-center justify-between mb-2">
            <button type="button" onClick={() => setCursor(new Date(cursor.getFullYear(), cursor.getMonth() - 1, 1))} className="text-slate-400 hover:text-white p-1">
              <ChevronLeft size={14} />
            </button>
            <span className="text-xs font-bold text-white">
              {cursor.toLocaleDateString('en-US', { month: 'long', year: 'numeric' })}
            </span>
            <button type="button" onClick={() => setCursor(new Date(cursor.getFullYear(), cursor.getMonth() + 1, 1))} className="text-slate-400 hover:text-white p-1">
              <ChevronRight size={14} />
            </button>
          </div>
          <div className="grid grid-cols-7 gap-1 text-center mb-1">
            {['S', 'M', 'T', 'W', 'T', 'F', 'S'].map((d, i) => (
              <span key={i} className="text-[9px] font-bold text-slate-500">{d}</span>
            ))}
          </div>
          <div className="grid grid-cols-7 gap-1">
            {cells.map((day, i) => {
              if (day === null) return <div key={i} />;
              const cellDate = new Date(cursor.getFullYear(), cursor.getMonth(), day);
              const isSelected = cellDate.toDateString() === value.toDateString();
              return (
                <button
                  type="button"
                  key={i}
                  onClick={() => { onChange(cellDate); setOpen(false); }}
                  className={`text-[11px] rounded-full h-6 w-6 flex items-center justify-center transition-colors ${
                    isSelected ? 'bg-[#38bdf8] text-[#0f172a] font-bold' : 'text-slate-300 hover:bg-[#2a3441]'
                  }`}
                >
                  {day}
                </button>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
}

interface DraftData {
  calendarId: string;
  title: string;
  recipients: string[];
  date: Date;
  startTime: string;
  endTime: string;
  location: string;
  notes: string;
  status: Exclude<SlotStatus, 'empty'>;
}

function InviteModal({
  slot,
  rep,
  daySlots,
  onClose,
  onSave,
}: {
  slot: SlotData;
  rep: Rep;
  daySlots: SlotData[];
  onClose: () => void;
  onSave: (data: DraftData, send: boolean) => void;
}) {
  const [draft, setDraft] = useState<DraftData>(() => ({
    calendarId: slot.calendarId ?? rep.id,
    title: slot.title ?? (slot.status === 'empty' ? '' : `${STATUS_META[slot.status as Exclude<SlotStatus, 'empty'>]?.label ?? ''}`),
    recipients: slot.recipients ?? [],
    date: dayToDate(slot.day),
    startTime: slot.startTime ?? slot.time,
    endTime: slot.endTime ?? addMinutesToTimeLabel(slot.time, 30),
    location: slot.location ?? '',
    notes: slot.notes ?? '',
    status: (slot.status === 'empty' ? 'open' : slot.status) as Exclude<SlotStatus, 'empty'>,
  }));

  const [recipientInput, setRecipientInput] = useState('');
  const [showRecipientSuggestions, setShowRecipientSuggestions] = useState(false);
  const [statusMenuOpen, setStatusMenuOpen] = useState(false);
  const [calendarMenuOpen, setCalendarMenuOpen] = useState(false);

  const suggestions = REPS.filter(
    r => r.name.toLowerCase().includes(recipientInput.toLowerCase()) && !draft.recipients.includes(r.name)
  ).slice(0, 5);

  const addRecipient = (name: string) => {
    if (!name.trim()) return;
    setDraft(d => ({ ...d, recipients: [...d.recipients, name.trim()] }));
    setRecipientInput('');
    setShowRecipientSuggestions(false);
  };

  const removeRecipient = (name: string) => {
    setDraft(d => ({ ...d, recipients: d.recipients.filter(r => r !== name) }));
  };

  const statusMeta = STATUS_META[draft.status];

  return (
    <div className="fixed inset-0 z-50 bg-black/60 backdrop-blur-sm flex items-center justify-center p-4" onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="bg-[#151e2b] border border-[#2a3441] rounded-lg shadow-2xl w-full max-w-4xl max-h-[92vh] flex flex-col overflow-hidden">

        {/* Top action bar */}
        <div className="bg-[#1a2333] border-b border-[#2a3441] px-4 py-2.5 flex items-center justify-between shrink-0">
          <div className="flex items-center gap-2">
            <button
              onClick={() => onSave(draft, false)}
              className="flex items-center gap-1.5 bg-[#2a3441] hover:bg-[#354256] text-white text-xs font-semibold px-3 py-1.5 rounded transition-colors"
            >
              <Save size={13} /> Save
            </button>
            <button
              onClick={() => onSave(draft, true)}
              className="flex items-center gap-1.5 bg-[#005a9e] hover:bg-[#0a6db6] text-white text-xs font-semibold px-3 py-1.5 rounded transition-colors"
            >
              <Send size={13} /> Send
            </button>
          </div>
          <button onClick={onClose} className="text-slate-400 hover:text-white p-1">
            <X size={16} />
          </button>
        </div>

        <div className="flex-1 overflow-hidden flex">
          {/* Main form */}
          <div className="flex-1 overflow-y-auto p-5 space-y-4 no-scrollbar">

            {/* Calendar selector */}
            <div className="relative">
              <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1 flex items-center gap-1.5">
                <CalendarIcon size={11} /> Calendar
              </label>
              <button
                type="button"
                onClick={() => setCalendarMenuOpen(o => !o)}
                className="w-full flex items-center justify-between bg-[#0f1722] border border-[#2a3441] rounded px-3 py-2 text-sm text-white hover:border-[#38bdf8] transition-colors"
              >
                <span>
                  {(() => {
                    const r = REPS.find(rr => rr.id === draft.calendarId);
                    return r ? `${r.name} — ${r.territory}` : 'Select calendar';
                  })()}
                </span>
                <ChevronDown size={13} className="text-slate-400" />
              </button>
              {calendarMenuOpen && (
                <div className="absolute z-40 top-full mt-1 left-0 right-0 bg-[#151e2b] border border-[#2a3441] rounded-md shadow-2xl max-h-56 overflow-y-auto">
                  {REPS.map(r => (
                    <button
                      key={r.id}
                      type="button"
                      onClick={() => { setDraft(d => ({ ...d, calendarId: r.id })); setCalendarMenuOpen(false); }}
                      className="w-full text-left px-3 py-2 text-sm text-slate-200 hover:bg-[#2a3441] flex items-center justify-between"
                    >
                      <span>{r.name}</span>
                      <span className="text-[10px] font-mono text-slate-500">{r.territory} • {r.zip}</span>
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Title */}
            <div>
              <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1 flex items-center gap-1.5">
                <Type size={11} /> Title
              </label>
              <input
                type="text"
                value={draft.title}
                onChange={(e) => setDraft(d => ({ ...d, title: e.target.value }))}
                placeholder="Add a title"
                className="w-full bg-[#0f1722] border border-[#2a3441] rounded px-3 py-2 text-sm text-white placeholder:text-slate-500 focus:outline-none focus:border-[#38bdf8]"
              />
            </div>

            {/* Recipients */}
            <div className="relative">
              <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1 flex items-center gap-1.5">
                <User size={11} /> Recipients
              </label>
              <div className="w-full min-h-[38px] bg-[#0f1722] border border-[#2a3441] rounded px-2 py-1.5 flex flex-wrap gap-1.5 items-center focus-within:border-[#38bdf8]">
                {draft.recipients.map(name => (
                  <span key={name} className="flex items-center gap-1 bg-[#2a3441] text-slate-200 text-xs px-2 py-1 rounded-full">
                    {name}
                    <button onClick={() => removeRecipient(name)} className="hover:text-white text-slate-400">
                      <X size={10} />
                    </button>
                  </span>
                ))}
                <input
                  type="text"
                  value={recipientInput}
                  onChange={(e) => { setRecipientInput(e.target.value); setShowRecipientSuggestions(true); }}
                  onFocus={() => setShowRecipientSuggestions(true)}
                  onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); addRecipient(recipientInput); } }}
                  placeholder={draft.recipients.length === 0 ? 'Type a name and press Enter...' : ''}
                  className="flex-1 min-w-[100px] bg-transparent text-sm text-white placeholder:text-slate-500 focus:outline-none py-0.5"
                />
              </div>
              {showRecipientSuggestions && suggestions.length > 0 && (
                <div className="absolute z-40 top-full mt-1 left-0 right-0 bg-[#151e2b] border border-[#2a3441] rounded-md shadow-2xl max-h-40 overflow-y-auto">
                  {suggestions.map(r => (
                    <button
                      key={r.id}
                      type="button"
                      onClick={() => addRecipient(r.name)}
                      className="w-full text-left px-3 py-1.5 text-sm text-slate-200 hover:bg-[#2a3441]"
                    >
                      {r.name} <span className="text-[10px] text-slate-500 font-mono ml-1">{r.territory}</span>
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Date + times */}
            <div className="grid grid-cols-3 gap-3">
              <div className="col-span-1">
                <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1 block">Date</label>
                <DatePicker value={draft.date} onChange={(d) => setDraft(prev => ({ ...prev, date: d }))} />
              </div>
              <div>
                <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1 flex items-center gap-1.5">
                  <Clock size={11} /> Start
                </label>
                <select
                  value={draft.startTime}
                  onChange={(e) => setDraft(d => ({ ...d, startTime: e.target.value }))}
                  className="w-full bg-[#0f1722] border border-[#2a3441] rounded px-2 py-2 text-sm text-white focus:outline-none focus:border-[#38bdf8]"
                >
                  {TIMES.map(t => <option key={t} value={t}>{t}</option>)}
                </select>
              </div>
              <div>
                <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1 flex items-center gap-1.5">
                  <Clock size={11} /> End
                </label>
                <select
                  value={draft.endTime}
                  onChange={(e) => setDraft(d => ({ ...d, endTime: e.target.value }))}
                  className="w-full bg-[#0f1722] border border-[#2a3441] rounded px-2 py-2 text-sm text-white focus:outline-none focus:border-[#38bdf8]"
                >
                  {TIMES.map(t => <option key={t} value={t}>{t}</option>)}
                </select>
              </div>
            </div>

            {/* Location */}
            <div>
              <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1 flex items-center gap-1.5">
                <MapPin size={11} /> Location
              </label>
              <input
                type="text"
                value={draft.location}
                onChange={(e) => setDraft(d => ({ ...d, location: e.target.value }))}
                placeholder="Add a location"
                className="w-full bg-[#0f1722] border border-[#2a3441] rounded px-3 py-2 text-sm text-white placeholder:text-slate-500 focus:outline-none focus:border-[#38bdf8]"
              />
            </div>

            {/* Status */}
            <div className="relative">
              <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1 block">Status</label>
              <button
                type="button"
                onClick={() => setStatusMenuOpen(o => !o)}
                className="w-full flex items-center justify-between bg-[#0f1722] border border-[#2a3441] rounded px-3 py-2 text-sm text-white hover:border-[#38bdf8] transition-colors"
              >
                <span className="flex items-center gap-2">
                  <span className="w-2.5 h-2.5 rounded-sm" style={{ backgroundColor: statusMeta.bg }}></span>
                  {statusMeta.label}
                </span>
                <ChevronDown size={13} className="text-slate-400" />
              </button>
              {statusMenuOpen && (
                <div className="absolute z-40 top-full mt-1 left-0 right-0 bg-[#151e2b] border border-[#2a3441] rounded-md shadow-2xl max-h-64 overflow-y-auto">
                  {STATUS_ORDER.map(key => {
                    const meta = STATUS_META[key];
                    return (
                      <button
                        key={key}
                        type="button"
                        onClick={() => { setDraft(d => ({ ...d, status: key })); setStatusMenuOpen(false); }}
                        className="w-full text-left px-3 py-2 text-sm text-slate-200 hover:bg-[#2a3441] flex items-center gap-2"
                      >
                        <span className="w-2.5 h-2.5 rounded-sm shrink-0" style={{ backgroundColor: meta.bg }}></span>
                        {meta.label}
                      </button>
                    );
                  })}
                </div>
              )}
            </div>

            {/* Notes */}
            <div>
              <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1 flex items-center gap-1.5">
                <AlignLeft size={11} /> Notes
              </label>
              <textarea
                value={draft.notes}
                onChange={(e) => setDraft(d => ({ ...d, notes: e.target.value }))}
                placeholder="Add notes for this event..."
                rows={4}
                className="w-full bg-[#0f1722] border border-[#2a3441] rounded px-3 py-2 text-sm text-white placeholder:text-slate-500 focus:outline-none focus:border-[#38bdf8] resize-none"
              />
            </div>
          </div>

          {/* Right side: day availability panel */}
          <div className="w-52 border-l border-[#2a3441] bg-[#0f1722] flex flex-col shrink-0">
            <div className="px-3 py-2.5 border-b border-[#2a3441]">
              <div className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">{slot.day}</div>
              <div className="text-xs text-slate-300 font-medium mt-0.5">{rep.name}'s Day</div>
            </div>
            <div className="flex-1 overflow-y-auto no-scrollbar">
              {daySlots.map(s => {
                const isRange = TIMES.indexOf(s.time) >= TIMES.indexOf(draft.startTime) && TIMES.indexOf(s.time) < TIMES.indexOf(draft.endTime);
                const meta = s.status !== 'empty' ? STATUS_META[s.status as Exclude<SlotStatus, 'empty'>] : null;
                return (
                  <button
                    type="button"
                    key={s.id}
                    onClick={() => setDraft(d => ({ ...d, startTime: s.time, endTime: addMinutesToTimeLabel(s.time, 30) }))}
                    className={`w-full flex items-center gap-2 px-3 py-1.5 text-left border-b border-[#1a2333] transition-colors ${
                      isRange ? 'bg-[#1a2333]' : 'hover:bg-[#151e2b]'
                    }`}
                  >
                    <span
                      className="w-2 h-2 rounded-full shrink-0"
                      style={{ backgroundColor: meta ? meta.bg : '#2a3441' }}
                    ></span>
                    <span className={`text-[11px] font-mono ${isRange ? 'text-white font-bold' : 'text-slate-400'}`}>{s.time}</span>
                  </button>
                );
              })}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

// --- Main component ---

export default function OutlookOverlay() {
  const [activeTab, setActiveTab] = useState<string>('master'); // 'master' | rep.id
  const [slots, setSlots] = useState<Record<string, SlotData>>(generateInitialSlots());
  const [modalSlotId, setModalSlotId] = useState<string | null>(null);

  // Filters
  const [searchQuery, setSearchQuery] = useState('');
  const [territoryFilter, setTerritoryFilter] = useState<string>('ALL');

  const filteredReps = useMemo(() => {
    return REPS.filter(rep => {
      const matchesSearch = rep.name.toLowerCase().includes(searchQuery.toLowerCase());
      const matchesTerritory = territoryFilter === 'ALL' || rep.territory === territoryFilter;
      return matchesSearch && matchesTerritory;
    });
  }, [searchQuery, territoryFilter]);

  const getSlot = (repId: string, day: string, time: string): SlotData => {
    const id = `${repId}-${day}-${time}`;
    return slots[id] || { id, repId, time, day, status: 'empty' };
  };

  const openModalFor = (slot: SlotData) => setModalSlotId(slot.id);
  const closeModal = () => setModalSlotId(null);

  const handleSaveModal = (slot: SlotData, data: DraftData) => {
    // The calendar dropdown lets a dispatcher move the appointment to a different
    // rep's grid. Recompute the target cell (rep/day/time) from the draft and
    // relocate the slot's data there, clearing the original cell if it moved.
    const computedDayName = data.date.toLocaleDateString('en-US', { weekday: 'long' });
    const newDay = DAYS.includes(computedDayName) ? computedDayName : slot.day;
    const newRepId = data.calendarId;
    const newTime = data.startTime;
    const newId = `${newRepId}-${newDay}-${newTime}`;

    setSlots(prev => {
      const next = { ...prev };
      if (newId !== slot.id) {
        delete next[slot.id];
      }
      next[newId] = {
        id: newId,
        repId: newRepId,
        day: newDay,
        time: newTime,
        status: data.status,
        calendarId: newRepId,
        title: data.title,
        recipients: data.recipients,
        location: data.location,
        notes: data.notes,
        startTime: data.startTime,
        endTime: data.endTime,
      };
      return next;
    });
    closeModal();
  };

  const renderSlot = (slot: SlotData, rep: Rep) => {
    let bgStyle: React.CSSProperties = { backgroundColor: '#1a2333', borderColor: '#2a3441' };
    let textColor = '#94a3b8';
    let borderClass = 'border-dashed';

    if (slot.status !== 'empty') {
      const meta = STATUS_META[slot.status];
      bgStyle = { backgroundColor: meta.bg, borderColor: meta.border, boxShadow: `0 0 10px ${meta.bg}4d` };
      textColor = meta.text;
      borderClass = 'border-solid';
    }

    return (
      <div
        key={slot.id}
        onClick={() => openModalFor(slot)}
        style={bgStyle}
        className={`relative h-12 w-full border ${borderClass} rounded-sm cursor-pointer transition-colors duration-150 flex items-center justify-center p-1 group overflow-hidden hover:brightness-110`}
      >
        {slot.status !== 'empty' && (
          <div className="flex flex-col items-center justify-center w-full leading-tight font-sans tracking-tight">
            <span className="text-[10px] font-bold truncate w-full text-center uppercase" style={{ color: textColor }}>
              {rep.name}
            </span>
            <div className="flex items-center gap-1 text-[9px] font-mono mt-0.5 opacity-80" style={{ color: textColor }}>
              <span className="font-semibold">{rep.territory}</span>
              <span className="opacity-50">•</span>
              <span>{rep.zip}</span>
            </div>
          </div>
        )}

        {/* Hover Affordance */}
        <div className="absolute inset-0 bg-black/40 flex items-center justify-center opacity-0 group-hover:opacity-100 transition-opacity backdrop-blur-[1px]">
          <div className="flex items-center gap-1 text-white text-[10px] font-medium bg-black/60 px-2 py-1 rounded-full">
            <CalendarIcon size={10} className="text-white" />
            <span>{slot.status === 'empty' ? 'Schedule' : 'Edit'}</span>
          </div>
        </div>
      </div>
    );
  };

  const modalSlot = modalSlotId ? slots[modalSlotId] || null : null;
  const modalRep = modalSlot ? REPS.find(r => r.id === modalSlot.repId) : null;

  return (
    <div className="w-full h-[100dvh] flex flex-col font-sans bg-[#0A1118] text-slate-300 overflow-hidden selection:bg-orange-500/30">

      {/* Fake Outlook Chrome */}
      <div className="h-10 bg-[#005a9e] flex items-center px-4 justify-between shrink-0 select-none border-b border-[#004a80]">
        <div className="flex items-center gap-4">
          <div className="flex gap-1.5">
            {Array.from({ length: 9 }).map((_, i) => (
              <div key={i} className="w-2 h-2 rounded-full bg-white/20"></div>
            ))}
          </div>
          <div className="flex items-center gap-2 text-white text-sm font-medium">
            <CalendarIcon size={16} />
            <span>KitchenMart Dispatch</span>
          </div>
        </div>
        <div className="flex items-center gap-3">
          <Mail size={16} className="text-white/70 hover:text-white cursor-pointer" />
          <CalendarIcon size={16} className="text-white/70 hover:text-white cursor-pointer" />
          <Users size={16} className="text-white/70 hover:text-white cursor-pointer" />
        </div>
      </div>

      {/* Main App Container */}
      <div className="flex-1 flex flex-col overflow-hidden bg-[#0A1118]">

        {/* Header / Tabs */}
        <div className="bg-[#0f1722] border-b border-[#1a2333] pt-2 px-2 shrink-0 flex flex-col">
          <div className="flex items-end overflow-x-auto no-scrollbar gap-1 px-2 pb-0">
            <button
              onClick={() => setActiveTab('master')}
              className={`px-4 py-2 text-xs font-bold uppercase tracking-wider rounded-t-md transition-all flex items-center gap-2 ${
                activeTab === 'master'
                ? 'bg-[#1a2333] text-white border-t-2 border-[#38bdf8]'
                : 'bg-transparent text-slate-500 hover:text-slate-300 hover:bg-[#151e2b]'
              }`}
            >
              <Map size={14} />
              Master Board
            </button>

            <div className="w-px h-6 bg-[#2a3441] mx-1 self-center"></div>

            {REPS.map(rep => (
              <button
                key={rep.id}
                onClick={() => setActiveTab(rep.id)}
                className={`px-4 py-2 text-xs font-semibold whitespace-nowrap rounded-t-md transition-all flex flex-col items-start ${
                  activeTab === rep.id
                  ? 'bg-[#1a2333] text-white border-t-2 border-[#ff6b35]'
                  : 'bg-transparent text-slate-500 hover:text-slate-300 hover:bg-[#151e2b]'
                }`}
              >
                <span>{rep.name}</span>
                {activeTab === rep.id && (
                  <span className="text-[9px] text-[#ff6b35] font-mono -mt-0.5">{rep.territory} • {rep.zip}</span>
                )}
              </button>
            ))}
          </div>
        </div>

        {/* Toolbar */}
        {activeTab === 'master' && (
          <div className="bg-[#1a2333] py-2 px-4 flex items-center justify-between gap-4 border-b border-[#2a3441] shrink-0 flex-wrap">
            <div className="flex items-center gap-3">
              <div className="relative">
                <Search size={14} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" />
                <input
                  type="text"
                  placeholder="Find rep or zip..."
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  className="bg-[#0f1722] border border-[#2a3441] rounded text-sm text-white pl-8 pr-3 py-1.5 focus:outline-none focus:border-[#38bdf8] focus:ring-1 focus:ring-[#38bdf8] w-48 transition-all placeholder:text-slate-500"
                />
                {searchQuery && (
                  <button onClick={() => setSearchQuery('')} className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-white">
                    <X size={12} />
                  </button>
                )}
              </div>

              <div className="h-5 w-px bg-[#2a3441]"></div>

              <div className="flex items-center gap-1.5">
                <Filter size={14} className="text-slate-400" />
                <span className="text-xs font-medium text-slate-400 uppercase tracking-wider">Territory:</span>
                <div className="flex bg-[#0f1722] rounded border border-[#2a3441] p-0.5">
                  {['ALL', 'NWD', 'SWD', 'NED', 'SED', 'CEN'].map(t => (
                    <button
                      key={t}
                      onClick={() => setTerritoryFilter(t)}
                      className={`px-2.5 py-1 text-[10px] font-bold rounded transition-colors ${
                        territoryFilter === t
                        ? 'bg-[#2a3441] text-white'
                        : 'text-slate-500 hover:text-slate-300'
                      }`}
                    >
                      {t}
                    </button>
                  ))}
                </div>
              </div>
            </div>

            <Legend compact />
          </div>
        )}

        {/* Calendar Grid Container */}
        <div className="flex-1 overflow-auto bg-[#0A1118] relative no-scrollbar">

          {/* MASTER VIEW */}
          {activeTab === 'master' && (
            <div className="min-w-max p-4">
              <div className="grid" style={{ gridTemplateColumns: `auto repeat(${filteredReps.length}, minmax(110px, 1fr))` }}>

                {/* Header Row */}
                <div className="sticky top-0 z-20 bg-[#0A1118]/90 backdrop-blur-md border-b border-[#2a3441] pb-2 pt-1 px-2 text-right self-end">
                  <span className="text-[10px] font-bold text-slate-500 uppercase tracking-widest flex justify-end items-center gap-1">
                    <Clock size={12} /> Time
                  </span>
                </div>
                {filteredReps.map(rep => (
                  <div key={rep.id} className="sticky top-0 z-10 bg-[#0A1118]/90 backdrop-blur-md border-b border-[#2a3441] pb-2 pt-1 px-1 text-center">
                    <div className="text-sm font-bold text-slate-200">{rep.name}</div>
                    <div className="text-[10px] font-mono text-slate-400 mt-0.5">{rep.territory} • {rep.zip}</div>
                  </div>
                ))}

                {/* Grid Body */}
                {TIMES.map(time => (
                  <React.Fragment key={time}>
                    {/* Time Label Column */}
                    <div className="sticky left-0 z-10 bg-[#0A1118]/95 border-r border-[#1a2333] pr-3 py-2 flex items-center justify-end w-20">
                      <span className="text-[11px] font-mono font-medium text-slate-400">{time}</span>
                    </div>

                    {/* Slots Columns */}
                    {filteredReps.map(rep => {
                      const slot = getSlot(rep.id, 'Monday', time); // Master defaults to Today (Monday)
                      return (
                        <div key={`${rep.id}-${time}`} className="border-b border-r border-[#1a2333] p-1">
                          {renderSlot(slot, rep)}
                        </div>
                      );
                    })}
                  </React.Fragment>
                ))}
              </div>
            </div>
          )}

          {/* INDIVIDUAL REP VIEW */}
          {activeTab !== 'master' && (
            <div className="p-4 h-full flex flex-col">

              <div className="mb-4 flex items-start justify-between flex-wrap gap-3">
                <div>
                  <h2 className="text-xl font-bold text-white flex items-center gap-2">
                    {REPS.find(r => r.id === activeTab)?.name}'s Schedule
                  </h2>
                  <div className="flex items-center gap-2 mt-1">
                    <span className="bg-[#1a2333] text-slate-300 text-xs font-mono px-2 py-0.5 rounded border border-[#2a3441]">
                      Territory: {REPS.find(r => r.id === activeTab)?.territory}
                    </span>
                    <span className="bg-[#1a2333] text-slate-300 text-xs font-mono px-2 py-0.5 rounded border border-[#2a3441]">
                      Base Zip: {REPS.find(r => r.id === activeTab)?.zip}
                    </span>
                  </div>
                </div>

                <div className="bg-[#1a2333] px-3 py-2 rounded-lg border border-[#2a3441]">
                  <Legend compact />
                </div>
              </div>

              <div className="flex-1 overflow-auto no-scrollbar border border-[#1a2333] rounded-lg bg-[#0f1722]">
                <div className="grid grid-cols-[80px_repeat(5,1fr)] min-w-[800px]">

                  {/* Header */}
                  <div className="sticky top-0 z-20 bg-[#151e2b] border-b border-[#2a3441] p-3 text-right">
                    <span className="text-[10px] font-bold text-slate-500 uppercase tracking-widest">Time</span>
                  </div>
                  {DAYS.map(day => (
                    <div key={day} className="sticky top-0 z-10 bg-[#151e2b] border-b border-l border-[#2a3441] p-3 text-center">
                      <span className="text-sm font-bold text-slate-200">{day}</span>
                    </div>
                  ))}

                  {/* Body */}
                  {TIMES.map(time => (
                    <React.Fragment key={time}>
                      <div className="sticky left-0 z-10 bg-[#151e2b] border-b border-[#1a2333] pr-3 py-2 flex items-center justify-end">
                        <span className="text-[11px] font-mono font-medium text-slate-400">{time}</span>
                      </div>

                      {DAYS.map(day => {
                        const rep = REPS.find(r => r.id === activeTab)!;
                        const slot = getSlot(activeTab, day, time);
                        return (
                          <div key={`${day}-${time}`} className="border-b border-l border-[#1a2333] p-1.5">
                            {renderSlot(slot, rep)}
                          </div>
                        );
                      })}
                    </React.Fragment>
                  ))}
                </div>
              </div>
            </div>
          )}

        </div>
      </div>

      {/* Outlook-style invite modal */}
      {modalSlot && modalRep && (
        <InviteModal
          slot={modalSlot}
          rep={modalRep}
          daySlots={TIMES.map(t => getSlot(modalSlot.repId, modalSlot.day, t))}
          onClose={closeModal}
          onSave={(data) => handleSaveModal(modalSlot, data)}
        />
      )}
    </div>
  );
}
