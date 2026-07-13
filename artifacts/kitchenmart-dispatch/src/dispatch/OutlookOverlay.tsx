import React, { useState, useMemo, useRef, useEffect, useCallback } from 'react';
import {
  Search, Map as MapIcon, Filter, Clock, X, RefreshCw, Mail, Calendar as CalendarIcon,
  Users, ChevronDown, ChevronLeft, ChevronRight, Send, Save, MapPin,
  AlignLeft, User, Type, Trash2, AlertTriangle, Loader2
} from 'lucide-react';
import {
  ApiError,
  createEvent,
  deleteEvent,
  fetchHubspotDeals,
  fetchMicrosoftAuthStatus,
  fetchReps,
  fetchSchedule,
  logoutMicrosoft,
  searchHubspotContacts,
  startMicrosoftLogin,
  updateEvent,
  updateRep,
  type ApiHubspotContact,
  type ApiHubspotDeal,
  type ApiRep,
  type ApiScheduleItem,
  type ApiSlotStatus,
  type MicrosoftAuthStatus,
} from './api';

// --- Types ---
// Real Outlook data never comes back as "empty" — a business-hour slot
// with no Graph event is "open" (available to book). "empty" only ever
// existed for the pre-data mockup and has been removed.
type SlotStatus = ApiSlotStatus;
type Rep = ApiRep;

const STATUS_META: Record<SlotStatus, { label: string; bg: string; border: string; text: string }> = {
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

const STATUS_ORDER = Object.keys(STATUS_META) as SlotStatus[];

// 08:00 through 17:30 in 30-minute steps (minutes-from-midnight), matching
// the 30-minute grid the /schedule endpoint returns.
const BUSINESS_START_MIN = 8 * 60;
const BUSINESS_END_MIN = 18 * 60;
const SLOT_STEP_MIN = 30;
const TIME_SLOTS: number[] = [];
for (let m = BUSINESS_START_MIN; m < BUSINESS_END_MIN; m += SLOT_STEP_MIN) TIME_SLOTS.push(m);

function minutesToLabel(minutes: number): string {
  const d = new Date(2000, 0, 1, Math.floor(minutes / 60), minutes % 60);
  return d.toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit' });
}

const TIME_LABELS = TIME_SLOTS.map(minutesToLabel);

function getMonday(d: Date): Date {
  const date = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const day = date.getDay();
  const diff = day === 0 ? -6 : 1 - day;
  date.setDate(date.getDate() + diff);
  return date;
}

function fmtDate(d: Date): string {
  return d.toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric', year: 'numeric' });
}

// KitchenMart's business hours are fixed to this timezone regardless of
// where a dispatcher's computer happens to be set — this MUST match
// DEFAULT_TIME_ZONE in artifacts/api-server/src/routes/events.ts /
// schedule.ts, since the server treats the ISO instants we send as
// wall-clock times in this zone.
const BUSINESS_TIME_ZONE = 'America/New_York';

// Returns how far ahead of UTC `timeZone` is, in minutes, at the instant
// `date` represents (positive = ahead of UTC, e.g. EDT = -240).
function getTimeZoneOffsetMinutes(date: Date, timeZone: string): number {
  const dtf = new Intl.DateTimeFormat('en-US', {
    timeZone,
    hourCycle: 'h23',
    year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit',
  });
  const map: Record<string, string> = {};
  for (const part of dtf.formatToParts(date)) map[part.type] = part.value;
  const asUtc = Date.UTC(
    Number(map.year), Number(map.month) - 1, Number(map.day),
    Number(map.hour), Number(map.minute), Number(map.second),
  );
  return (asUtc - date.getTime()) / 60_000;
}

// Converts a wall-clock date/time (as a dispatcher would read it on a
// clock in `timeZone`) into the UTC instant it represents, independent of
// the browser's own timezone. Re-checks the offset at the computed
// instant so DST transitions near the boundary resolve correctly.
function zonedTimeToUtc(year: number, month: number, day: number, hours: number, minutes: number, timeZone: string): Date {
  const utcGuess = Date.UTC(year, month, day, hours, minutes, 0, 0);
  const offsetGuess = getTimeZoneOffsetMinutes(new Date(utcGuess), timeZone);
  let utcMillis = utcGuess - offsetGuess * 60_000;
  const offsetAtResult = getTimeZoneOffsetMinutes(new Date(utcMillis), timeZone);
  if (offsetAtResult !== offsetGuess) {
    utcMillis = utcGuess - offsetAtResult * 60_000;
  }
  return new Date(utcMillis);
}

// Reads the wall-clock date/time an instant corresponds to in `timeZone`
// — the inverse of zonedTimeToUtc, used to place server-provided UTC
// instants into the correct grid day/slot regardless of the dispatcher's
// local timezone.
function getZonedDateParts(date: Date, timeZone: string): { year: number; month: number; day: number; hour: number; minute: number } {
  const dtf = new Intl.DateTimeFormat('en-US', {
    timeZone,
    hourCycle: 'h23',
    year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit',
  });
  const map: Record<string, string> = {};
  for (const part of dtf.formatToParts(date)) map[part.type] = part.value;
  return {
    year: Number(map.year),
    month: Number(map.month) - 1,
    day: Number(map.day),
    hour: Number(map.hour),
    minute: Number(map.minute),
  };
}

// Combines a calendar day (the day the dispatcher picked, by local
// calendar date — day selection itself isn't timezone-sensitive) with a
// business-hours minute offset, producing the UTC instant for that
// wall-clock time in KitchenMart's fixed business timezone.
function combineDateAndMinutes(date: Date, minutes: number): Date {
  return zonedTimeToUtc(
    date.getFullYear(), date.getMonth(), date.getDate(),
    Math.floor(minutes / 60), minutes % 60,
    BUSINESS_TIME_ZONE,
  );
}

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

// A grid cell is either backed by a real Graph event (item present) or an
// open slot we synthesized locally because /schedule returned no event
// covering that half hour.
interface SlotView {
  repId: number;
  date: Date; // the calendar day this cell falls on
  startMinutes: number;
  item: ApiScheduleItem | null;
}

function slotStatus(slot: SlotView): SlotStatus {
  return slot.item?.status ?? 'open';
}

interface DraftData {
  calendarId: number;
  title: string;
  attendeeEmails: string[];
  date: Date;
  startTime: string;
  endTime: string;
  location: string;
  notes: string;
  status: SlotStatus;
  hubspotContactId: string | null;
  hubspotDealId: string | null;
}

function HubspotContactSearch({
  onSelect,
}: {
  onSelect: (contact: ApiHubspotContact, deal: ApiHubspotDeal | null) => void;
}) {
  const [query, setQuery] = useState('');
  const [results, setResults] = useState<ApiHubspotContact[]>([]);
  const [status, setStatus] = useState<'idle' | 'loading' | 'error'>('idle');
  const [error, setError] = useState('');
  const [selected, setSelected] = useState<ApiHubspotContact | null>(null);
  const [deals, setDeals] = useState<ApiHubspotDeal[]>([]);
  const [dealsStatus, setDealsStatus] = useState<'idle' | 'loading' | 'error'>('idle');

  const runSearch = async () => {
    if (query.trim().length < 2) {
      setError('Type at least 2 characters');
      setStatus('error');
      return;
    }
    setStatus('loading');
    try {
      const contacts = await searchHubspotContacts(query.trim());
      setResults(contacts);
      setStatus('idle');
    } catch (err) {
      setError(err instanceof ApiError ? err.message : 'Could not search HubSpot contacts');
      setStatus('error');
    }
  };

  const pickContact = async (contact: ApiHubspotContact) => {
    setSelected(contact);
    setResults([]);
    setDealsStatus('loading');
    try {
      const contactDeals = await fetchHubspotDeals(contact.id);
      setDeals(contactDeals);
      setDealsStatus('idle');
      onSelect(contact, contactDeals[0] ?? null);
    } catch {
      setDeals([]);
      setDealsStatus('error');
      onSelect(contact, null);
    }
  };

  return (
    <div>
      <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1 flex items-center gap-1.5">
        <Search size={11} /> HubSpot Contact
      </label>
      {selected ? (
        <div className="bg-[#0f1722] border border-[#2a3441] rounded px-3 py-2 flex items-center justify-between">
          <div>
            <div className="text-sm text-white font-medium">{selected.name}</div>
            <div className="text-[10px] text-slate-400 font-mono">{selected.email ?? 'no email'} • {selected.phone ?? 'no phone'}</div>
          </div>
          <button
            type="button"
            onClick={() => { setSelected(null); setDeals([]); }}
            className="text-slate-400 hover:text-white p-1"
          >
            <X size={13} />
          </button>
        </div>
      ) : (
        <div className="flex gap-2">
          <input
            type="text"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); runSearch(); } }}
            placeholder="Search name, email, or phone..."
            className="flex-1 bg-[#0f1722] border border-[#2a3441] rounded px-3 py-2 text-sm text-white placeholder:text-slate-500 focus:outline-none focus:border-[#38bdf8]"
          />
          <button
            type="button"
            onClick={runSearch}
            className="bg-[#2a3441] hover:bg-[#354256] text-white text-xs font-semibold px-3 rounded transition-colors"
          >
            {status === 'loading' ? <Loader2 size={13} className="animate-spin" /> : 'Search'}
          </button>
        </div>
      )}
      {status === 'error' && <p className="text-[11px] text-rose-400 mt-1">{error}</p>}
      {results.length > 0 && (
        <div className="mt-1 bg-[#151e2b] border border-[#2a3441] rounded-md shadow-2xl max-h-40 overflow-y-auto">
          {results.map(c => (
            <button
              key={c.id}
              type="button"
              onClick={() => pickContact(c)}
              className="w-full text-left px-3 py-2 text-sm text-slate-200 hover:bg-[#2a3441] flex items-center justify-between"
            >
              <span>{c.name}</span>
              <span className="text-[10px] text-slate-500 font-mono">{c.email ?? c.phone ?? ''}</span>
            </button>
          ))}
        </div>
      )}
      {selected && dealsStatus === 'loading' && <p className="text-[11px] text-slate-500 mt-1">Loading deals…</p>}
      {selected && deals.length > 0 && (
        <div className="mt-1 text-[11px] text-slate-400">
          Associated deal: <span className="text-slate-200 font-medium">{deals[0].name}</span>
          {deals[0].stage ? <span className="text-slate-500"> ({deals[0].stage})</span> : null}
        </div>
      )}
    </div>
  );
}

function InviteModal({
  slot,
  rep,
  reps,
  daySlots,
  onClose,
  onSave,
  onDelete,
  saving,
  saveError,
}: {
  slot: SlotView;
  rep: Rep;
  reps: Rep[];
  daySlots: SlotView[];
  onClose: () => void;
  onSave: (data: DraftData, send: boolean) => void;
  onDelete: () => void;
  saving: boolean;
  saveError: string | null;
}) {
  const item = slot.item;
  const [draft, setDraft] = useState<DraftData>(() => ({
    calendarId: slot.repId,
    title: item?.title ?? (slotStatus(slot) === 'open' ? '' : STATUS_META[slotStatus(slot)].label),
    attendeeEmails: item?.attendees ?? [],
    date: slot.date,
    startTime: TIME_LABELS[TIME_SLOTS.indexOf(slot.startMinutes)] ?? TIME_LABELS[0],
    endTime: TIME_LABELS[Math.min(TIME_SLOTS.length - 1, TIME_SLOTS.indexOf(slot.startMinutes) + 1)] ?? TIME_LABELS[1],
    location: item?.location ?? '',
    notes: item?.notes ?? '',
    status: slotStatus(slot),
    hubspotContactId: item?.hubspotContactId ?? null,
    hubspotDealId: item?.hubspotDealId ?? null,
  }));

  const [recipientInput, setRecipientInput] = useState('');
  const [statusMenuOpen, setStatusMenuOpen] = useState(false);
  const [calendarMenuOpen, setCalendarMenuOpen] = useState(false);

  const addRecipient = (email: string) => {
    const trimmed = email.trim();
    if (!trimmed || draft.attendeeEmails.includes(trimmed)) return;
    setDraft(d => ({ ...d, attendeeEmails: [...d.attendeeEmails, trimmed] }));
    setRecipientInput('');
  };

  const removeRecipient = (email: string) => {
    setDraft(d => ({ ...d, attendeeEmails: d.attendeeEmails.filter(r => r !== email) }));
  };

  const statusMeta = STATUS_META[draft.status];
  const isExisting = Boolean(item?.eventId);

  return (
    <div className="fixed inset-0 z-50 bg-black/60 backdrop-blur-sm flex items-center justify-center p-4" onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="bg-[#151e2b] border border-[#2a3441] rounded-lg shadow-2xl w-full max-w-4xl max-h-[92vh] flex flex-col overflow-hidden">

        {/* Top action bar */}
        <div className="bg-[#1a2333] border-b border-[#2a3441] px-4 py-2.5 flex items-center justify-between shrink-0">
          <div className="flex items-center gap-2">
            <button
              disabled={saving}
              onClick={() => onSave(draft, false)}
              className="flex items-center gap-1.5 bg-[#2a3441] hover:bg-[#354256] disabled:opacity-50 text-white text-xs font-semibold px-3 py-1.5 rounded transition-colors"
            >
              {saving ? <Loader2 size={13} className="animate-spin" /> : <Save size={13} />} Save
            </button>
            <button
              disabled={saving}
              onClick={() => onSave(draft, true)}
              className="flex items-center gap-1.5 bg-[#005a9e] hover:bg-[#0a6db6] disabled:opacity-50 text-white text-xs font-semibold px-3 py-1.5 rounded transition-colors"
            >
              {saving ? <Loader2 size={13} className="animate-spin" /> : <Send size={13} />} Send
            </button>
            {isExisting && (
              <button
                disabled={saving}
                onClick={onDelete}
                className="flex items-center gap-1.5 bg-[#7f1d1d] hover:bg-[#991b1b] disabled:opacity-50 text-white text-xs font-semibold px-3 py-1.5 rounded transition-colors"
              >
                <Trash2 size={13} /> Cancel booking
              </button>
            )}
          </div>
          <button onClick={onClose} className="text-slate-400 hover:text-white p-1">
            <X size={16} />
          </button>
        </div>

        {saveError && (
          <div className="bg-[#3a1414] border-b border-[#5c1414] px-4 py-2 flex items-center gap-2 text-rose-300 text-xs shrink-0">
            <AlertTriangle size={13} /> {saveError}
          </div>
        )}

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
                    const r = reps.find(rr => rr.id === draft.calendarId);
                    return r ? `${r.name} — ${r.territory}` : 'Select calendar';
                  })()}
                </span>
                <ChevronDown size={13} className="text-slate-400" />
              </button>
              {calendarMenuOpen && (
                <div className="absolute z-40 top-full mt-1 left-0 right-0 bg-[#151e2b] border border-[#2a3441] rounded-md shadow-2xl max-h-56 overflow-y-auto">
                  {reps.map(r => (
                    <button
                      key={r.id}
                      type="button"
                      onClick={() => { setDraft(d => ({ ...d, calendarId: r.id })); setCalendarMenuOpen(false); }}
                      className="w-full text-left px-3 py-2 text-sm text-slate-200 hover:bg-[#2a3441] flex items-center justify-between"
                    >
                      <span>{r.name}</span>
                      <span className="text-[10px] font-mono text-slate-500">{r.territory} • {r.zipPrefix}</span>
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

            {/* Recipients (real attendee emails — Graph emails these on Send) */}
            <div className="relative">
              <label className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1 flex items-center gap-1.5">
                <User size={11} /> Attendee Emails
              </label>
              <div className="w-full min-h-[38px] bg-[#0f1722] border border-[#2a3441] rounded px-2 py-1.5 flex flex-wrap gap-1.5 items-center focus-within:border-[#38bdf8]">
                {draft.attendeeEmails.map(email => (
                  <span key={email} className="flex items-center gap-1 bg-[#2a3441] text-slate-200 text-xs px-2 py-1 rounded-full">
                    {email}
                    <button onClick={() => removeRecipient(email)} className="hover:text-white text-slate-400">
                      <X size={10} />
                    </button>
                  </span>
                ))}
                <input
                  type="email"
                  value={recipientInput}
                  onChange={(e) => setRecipientInput(e.target.value)}
                  onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); addRecipient(recipientInput); } }}
                  placeholder={draft.attendeeEmails.length === 0 ? 'homeowner@example.com — press Enter' : ''}
                  className="flex-1 min-w-[100px] bg-transparent text-sm text-white placeholder:text-slate-500 focus:outline-none py-0.5"
                />
              </div>
            </div>

            {/* HubSpot contact lookup */}
            <HubspotContactSearch
              onSelect={(contact, deal) => {
                setDraft(d => ({
                  ...d,
                  hubspotContactId: contact.id,
                  hubspotDealId: deal?.id ?? null,
                  attendeeEmails: contact.email && !d.attendeeEmails.includes(contact.email)
                    ? [...d.attendeeEmails, contact.email]
                    : d.attendeeEmails,
                }));
              }}
            />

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
                  {TIME_LABELS.map(t => <option key={t} value={t}>{t}</option>)}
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
                  {TIME_LABELS.map(t => <option key={t} value={t}>{t}</option>)}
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
              {draft.status === 'open' && isExisting && (
                <p className="text-[11px] text-slate-500 mt-1">Saving as "Open" deletes this Outlook event and frees the slot.</p>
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
              <div className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">
                {slot.date.toLocaleDateString('en-US', { weekday: 'long' })}
              </div>
              <div className="text-xs text-slate-300 font-medium mt-0.5">{rep.name}'s Day</div>
            </div>
            <div className="flex-1 overflow-y-auto no-scrollbar">
              {daySlots.map(s => {
                const label = TIME_LABELS[TIME_SLOTS.indexOf(s.startMinutes)];
                const isRange = TIME_SLOTS.indexOf(s.startMinutes) >= TIME_LABELS.indexOf(draft.startTime) && TIME_SLOTS.indexOf(s.startMinutes) < TIME_LABELS.indexOf(draft.endTime);
                const meta = STATUS_META[slotStatus(s)];
                return (
                  <button
                    type="button"
                    key={s.startMinutes}
                    onClick={() => setDraft(d => ({ ...d, startTime: label, endTime: TIME_LABELS[Math.min(TIME_LABELS.length - 1, TIME_SLOTS.indexOf(s.startMinutes) + 1)] }))}
                    className={`w-full flex items-center gap-2 px-3 py-1.5 text-left border-b border-[#1a2333] transition-colors ${
                      isRange ? 'bg-[#1a2333]' : 'hover:bg-[#151e2b]'
                    }`}
                  >
                    <span className="w-2 h-2 rounded-full shrink-0" style={{ backgroundColor: meta.bg }}></span>
                    <span className={`text-[11px] font-mono ${isRange ? 'text-white font-bold' : 'text-slate-400'}`}>{label}</span>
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

// Admin panel for fixing a rep's directory info — most importantly their
// real Microsoft 365 email/UPN — without a code change or redeploy.
// Availability reads and event creation immediately start using the new
// email on the very next request, since routes always look the rep row
// up fresh from the database.
interface RepEditState {
  name: string;
  email: string;
  territory: string;
  zipPrefix: string;
}

function ManageRepsPanel({
  reps,
  onClose,
  onSaved,
}: {
  reps: Rep[];
  onClose: () => void;
  onSaved: (updated: Rep) => void;
}) {
  const [editingId, setEditingId] = useState<number | null>(null);
  const [draft, setDraft] = useState<RepEditState | null>(null);
  const [savingId, setSavingId] = useState<number | null>(null);
  const [rowError, setRowError] = useState<string | null>(null);

  const startEdit = (rep: Rep) => {
    setEditingId(rep.id);
    setDraft({ name: rep.name, email: rep.email, territory: rep.territory, zipPrefix: rep.zipPrefix });
    setRowError(null);
  };

  const cancelEdit = () => {
    setEditingId(null);
    setDraft(null);
    setRowError(null);
  };

  const save = async (repId: number) => {
    if (!draft) return;
    setSavingId(repId);
    setRowError(null);
    try {
      const updated = await updateRep(repId, {
        name: draft.name.trim(),
        email: draft.email.trim(),
        territory: draft.territory.trim(),
        zipPrefix: draft.zipPrefix.trim(),
      });
      onSaved(updated);
      setEditingId(null);
      setDraft(null);
    } catch (err) {
      setRowError(err instanceof ApiError ? err.message : 'Could not save this rep.');
    } finally {
      setSavingId(null);
    }
  };

  return (
    <div className="fixed inset-0 z-[60] bg-black/60 flex items-center justify-center p-4" onMouseDown={onClose}>
      <div
        className="bg-[#151e2b] border border-[#2a3441] rounded-lg shadow-2xl w-full max-w-3xl max-h-[85vh] flex flex-col overflow-hidden"
        onMouseDown={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between px-5 py-3 border-b border-[#2a3441] shrink-0">
          <div className="flex items-center gap-2 text-white font-semibold">
            <Users size={16} /> Manage Reps
          </div>
          <button onClick={onClose} className="text-slate-400 hover:text-white p-1">
            <X size={16} />
          </button>
        </div>

        <p className="px-5 pt-3 text-xs text-slate-400">
          Fix a rep's real Microsoft 365 sign-in email (UPN) here — changes apply immediately to Outlook availability and new bookings, no redeploy needed.
        </p>

        <div className="flex-1 overflow-y-auto px-5 py-3">
          <table className="w-full text-sm">
            <thead>
              <tr className="text-left text-[10px] uppercase tracking-wider text-slate-500 border-b border-[#2a3441]">
                <th className="py-2 pr-2 font-bold">Name</th>
                <th className="py-2 pr-2 font-bold">Email / UPN</th>
                <th className="py-2 pr-2 font-bold">Territory</th>
                <th className="py-2 pr-2 font-bold">Zip Prefix</th>
                <th className="py-2 pr-2 font-bold text-right">Actions</th>
              </tr>
            </thead>
            <tbody>
              {reps.map((rep) => {
                const isEditing = editingId === rep.id;
                const isSaving = savingId === rep.id;
                return (
                  <tr key={rep.id} className="border-b border-[#1a2333]">
                    {isEditing && draft ? (
                      <>
                        <td className="py-1.5 pr-2">
                          <input
                            value={draft.name}
                            onChange={(e) => setDraft((d) => (d ? { ...d, name: e.target.value } : d))}
                            className="w-full bg-[#0f1722] border border-[#2a3441] rounded px-2 py-1 text-white text-xs focus:outline-none focus:border-[#38bdf8]"
                          />
                        </td>
                        <td className="py-1.5 pr-2">
                          <input
                            value={draft.email}
                            onChange={(e) => setDraft((d) => (d ? { ...d, email: e.target.value } : d))}
                            placeholder="name@kitchenmart.com"
                            className="w-full bg-[#0f1722] border border-[#2a3441] rounded px-2 py-1 text-white text-xs font-mono focus:outline-none focus:border-[#38bdf8]"
                          />
                        </td>
                        <td className="py-1.5 pr-2">
                          <input
                            value={draft.territory}
                            onChange={(e) => setDraft((d) => (d ? { ...d, territory: e.target.value } : d))}
                            className="w-20 bg-[#0f1722] border border-[#2a3441] rounded px-2 py-1 text-white text-xs focus:outline-none focus:border-[#38bdf8]"
                          />
                        </td>
                        <td className="py-1.5 pr-2">
                          <input
                            value={draft.zipPrefix}
                            onChange={(e) => setDraft((d) => (d ? { ...d, zipPrefix: e.target.value } : d))}
                            className="w-16 bg-[#0f1722] border border-[#2a3441] rounded px-2 py-1 text-white text-xs font-mono focus:outline-none focus:border-[#38bdf8]"
                          />
                        </td>
                        <td className="py-1.5 pr-2 text-right whitespace-nowrap">
                          <button
                            onClick={() => save(rep.id)}
                            disabled={isSaving}
                            className="inline-flex items-center gap-1 bg-[#38bdf8] hover:bg-[#0ea5e9] disabled:opacity-50 text-[#0f172a] text-xs font-semibold px-2.5 py-1 rounded mr-1.5"
                          >
                            {isSaving ? <Loader2 size={11} className="animate-spin" /> : <Save size={11} />}
                            Save
                          </button>
                          <button
                            onClick={cancelEdit}
                            disabled={isSaving}
                            className="text-slate-400 hover:text-white text-xs font-semibold px-2 py-1"
                          >
                            Cancel
                          </button>
                        </td>
                      </>
                    ) : (
                      <>
                        <td className="py-2 pr-2 text-slate-200">{rep.name}</td>
                        <td className="py-2 pr-2 text-slate-300 font-mono text-xs">{rep.email}</td>
                        <td className="py-2 pr-2 text-slate-400 font-mono text-xs">{rep.territory}</td>
                        <td className="py-2 pr-2 text-slate-400 font-mono text-xs">{rep.zipPrefix}</td>
                        <td className="py-2 pr-2 text-right">
                          <button
                            onClick={() => startEdit(rep)}
                            className="text-[#38bdf8] hover:text-white text-xs font-semibold px-2 py-1"
                          >
                            Edit
                          </button>
                        </td>
                      </>
                    )}
                  </tr>
                );
              })}
            </tbody>
          </table>
          {rowError && (
            <p className="mt-2 text-[11px] text-rose-400 flex items-center gap-1.5">
              <AlertTriangle size={11} /> {rowError}
            </p>
          )}
        </div>
      </div>
    </div>
  );
}

export default function OutlookOverlay() {
  const [activeTab, setActiveTab] = useState<'master' | number>('master');
  const [weekStart, setWeekStart] = useState<Date>(() => getMonday(new Date()));

  const [reps, setReps] = useState<Rep[] | null>(null);
  const [repsError, setRepsError] = useState<string | null>(null);

  const [schedule, setSchedule] = useState<ApiScheduleItem[] | null>(null);
  const [scheduleError, setScheduleError] = useState<string | null>(null);
  const [scheduleLoading, setScheduleLoading] = useState(false);

  const [modalKey, setModalKey] = useState<string | null>(null);
  const [saving, setSaving] = useState(false);
  const [saveError, setSaveError] = useState<string | null>(null);

  const [searchQuery, setSearchQuery] = useState('');
  const [territoryFilter, setTerritoryFilter] = useState<string>('ALL');
  const [manageRepsOpen, setManageRepsOpen] = useState(false);

  const [microsoftAuth, setMicrosoftAuth] = useState<MicrosoftAuthStatus | null>(null);
  const [microsoftAuthLoading, setMicrosoftAuthLoading] = useState(true);

  const days = useMemo(() => {
    return Array.from({ length: 5 }, (_, i) => {
      const d = new Date(weekStart);
      d.setDate(d.getDate() + i);
      return d;
    });
  }, [weekStart]);

  useEffect(() => {
    fetchReps()
      .then(setReps)
      .catch((err) => setRepsError(err instanceof ApiError ? err.message : 'Could not load the rep directory'));
  }, []);

  const loadMicrosoftAuth = useCallback(() => {
    setMicrosoftAuthLoading(true);
    fetchMicrosoftAuthStatus()
      .then(setMicrosoftAuth)
      .catch(() => setMicrosoftAuth({
        mode: 'unconfigured',
        connected: false,
        error: 'Could not check Microsoft connection status.',
      }))
      .finally(() => setMicrosoftAuthLoading(false));
  }, []);

  useEffect(() => {
    loadMicrosoftAuth();
  }, [loadMicrosoftAuth]);

  const loadSchedule = useCallback(() => {
    if (!reps || reps.length === 0) return;
    setScheduleLoading(true);
    setScheduleError(null);
    const start = combineDateAndMinutes(days[0], BUSINESS_START_MIN);
    const end = combineDateAndMinutes(days[days.length - 1], BUSINESS_END_MIN);
    fetchSchedule(reps.map(r => r.id), start, end)
      .then((res) => setSchedule(res.items))
      .catch((err) => {
        if (err instanceof ApiError) {
          if (err.status === 401 || err.code === 'token_expired') {
            setScheduleError('Microsoft sign-in required. Connect Outlook to load availability.');
          } else if (err.status === 403 || err.code === 'permission' || err.code === 'consent_required') {
            setScheduleError(err.message);
          } else {
            setScheduleError(err.message);
          }
        } else {
          setScheduleError('Could not load Outlook availability');
        }
      })
      .finally(() => setScheduleLoading(false));
  }, [reps, days]);

  useEffect(() => {
    loadSchedule();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [reps, weekStart]);

  const filteredReps = useMemo(() => {
    if (!reps) return [];
    return reps.filter(rep => {
      const matchesSearch = rep.name.toLowerCase().includes(searchQuery.toLowerCase());
      const matchesTerritory = territoryFilter === 'ALL' || rep.territory === territoryFilter;
      return matchesSearch && matchesTerritory;
    });
  }, [reps, searchQuery, territoryFilter]);

  const territories = useMemo(() => {
    if (!reps) return ['ALL'];
    return ['ALL', ...Array.from(new Set(reps.map(r => r.territory))).sort()];
  }, [reps]);

  const itemsByKey = useMemo(() => {
    const map = new Map<string, ApiScheduleItem>();
    if (!schedule) return map;
    for (const item of schedule) {
      // The server returns UTC instants; place them on the grid by their
      // wall-clock day/time in KitchenMart's business timezone, not the
      // dispatcher's local timezone.
      const start = new Date(item.start);
      const zoned = getZonedDateParts(start, BUSINESS_TIME_ZONE);
      const dayIdx = days.findIndex(
        d => d.getFullYear() === zoned.year && d.getMonth() === zoned.month && d.getDate() === zoned.day,
      );
      if (dayIdx === -1) continue;
      const minutesOfDay = zoned.hour * 60 + zoned.minute;
      if (!TIME_SLOTS.includes(minutesOfDay)) continue;
      map.set(`${item.repId}-${dayIdx}-${minutesOfDay}`, item);
    }
    return map;
  }, [schedule, days]);

  const getSlot = (repId: number, dayIdx: number, startMinutes: number): SlotView => {
    const item = itemsByKey.get(`${repId}-${dayIdx}-${startMinutes}`) ?? null;
    return { repId, date: days[dayIdx], startMinutes, item };
  };

  const openModalFor = (slot: SlotView) => {
    const dayIdx = days.findIndex(d => d.toDateString() === slot.date.toDateString());
    setModalKey(`${slot.repId}-${dayIdx}-${slot.startMinutes}`);
    setSaveError(null);
  };
  const closeModal = () => { setModalKey(null); setSaveError(null); };

  const modalSlot: SlotView | null = useMemo(() => {
    if (!modalKey) return null;
    const [repIdStr, dayIdxStr, minutesStr] = modalKey.split('-');
    const dayIdx = Number(dayIdxStr);
    if (dayIdx < 0 || dayIdx >= days.length) return null;
    return getSlot(Number(repIdStr), dayIdx, Number(minutesStr));
  }, [modalKey, days, itemsByKey]);

  const modalRep = modalSlot && reps ? reps.find(r => r.id === modalSlot.repId) ?? null : null;

  const handleSaveModal = async (slot: SlotView, data: DraftData, send: boolean) => {
    setSaving(true);
    setSaveError(null);
    try {
      const startIdx = TIME_LABELS.indexOf(data.startTime);
      const endIdx = TIME_LABELS.indexOf(data.endTime);
      const startMinutes = TIME_SLOTS[startIdx] ?? slot.startMinutes;
      const endMinutes = endIdx > startIdx ? (TIME_SLOTS[endIdx] ?? startMinutes + 30) : startMinutes + 30;
      const start = combineDateAndMinutes(data.date, startMinutes);
      const end = combineDateAndMinutes(data.date, endMinutes);

      if (data.status === 'open') {
        if (slot.item?.eventId) {
          await deleteEvent(slot.item.eventId);
        }
        await loadSchedule();
        closeModal();
        return;
      }

      const payload = {
        repId: data.calendarId,
        title: data.title || STATUS_META[data.status].label,
        start: start.toISOString(),
        end: end.toISOString(),
        status: data.status,
        location: data.location || undefined,
        notes: data.notes || undefined,
        attendeeEmails: data.attendeeEmails,
        notify: send,
        hubspotContactId: data.hubspotContactId ?? undefined,
        hubspotDealId: data.hubspotDealId ?? undefined,
      };

      if (slot.item?.eventId) {
        await updateEvent(slot.item.eventId, payload);
      } else {
        await createEvent(payload);
      }
      await loadSchedule();
      closeModal();
    } catch (err) {
      setSaveError(err instanceof ApiError ? err.message : 'Something went wrong saving this booking.');
    } finally {
      setSaving(false);
    }
  };

  const handleDeleteModal = async (slot: SlotView) => {
    if (!slot.item?.eventId) return;
    setSaving(true);
    setSaveError(null);
    try {
      await deleteEvent(slot.item.eventId);
      await loadSchedule();
      closeModal();
    } catch (err) {
      setSaveError(err instanceof ApiError ? err.message : 'Could not cancel this booking.');
    } finally {
      setSaving(false);
    }
  };

  const renderSlot = (slot: SlotView, rep: Rep) => {
    const status = slotStatus(slot);
    const meta = STATUS_META[status];
    const bgStyle: React.CSSProperties = { backgroundColor: meta.bg, borderColor: meta.border, boxShadow: `0 0 10px ${meta.bg}4d` };

    return (
      <div
        key={`${slot.repId}-${slot.date.toDateString()}-${slot.startMinutes}`}
        onClick={() => openModalFor(slot)}
        style={bgStyle}
        className="relative h-12 w-full border border-solid rounded-sm cursor-pointer transition-colors duration-150 flex items-center justify-center p-1 group overflow-hidden hover:brightness-110"
      >
        <div className="flex flex-col items-center justify-center w-full leading-tight font-sans tracking-tight">
          <span className="text-[10px] font-bold truncate w-full text-center uppercase" style={{ color: meta.text }}>
            {rep.name}
          </span>
          <div className="flex items-center gap-1 text-[9px] font-mono mt-0.5 opacity-80" style={{ color: meta.text }}>
            <span className="font-semibold">{rep.territory}</span>
            <span className="opacity-50">•</span>
            <span>{rep.zipPrefix}</span>
          </div>
        </div>

        {/* Hover Affordance */}
        <div className="absolute inset-0 bg-black/40 flex items-center justify-center opacity-0 group-hover:opacity-100 transition-opacity backdrop-blur-[1px]">
          <div className="flex items-center gap-1 text-white text-[10px] font-medium bg-black/60 px-2 py-1 rounded-full">
            <CalendarIcon size={10} className="text-white" />
            <span>{status === 'open' ? 'Schedule' : 'Edit'}</span>
          </div>
        </div>
      </div>
    );
  };

  const activeRep = typeof activeTab === 'number' && reps ? reps.find(r => r.id === activeTab) : null;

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
          {!microsoftAuthLoading && microsoftAuth && (
            microsoftAuth.connected ? (
              <div className="flex items-center gap-2 text-[11px] text-emerald-200/90 bg-emerald-950/40 border border-emerald-800/50 rounded-full px-2.5 py-1">
                <span className="w-1.5 h-1.5 rounded-full bg-emerald-400"></span>
                <span>
                  Outlook {microsoftAuth.mode === 'entra-delegated' && microsoftAuth.user?.email
                    ? `• ${microsoftAuth.user.email}`
                    : microsoftAuth.mode === 'entra-app'
                      ? '• app connected'
                      : '• connected'}
                </span>
                {microsoftAuth.mode === 'entra-delegated' && (
                  <button
                    onClick={() => logoutMicrosoft().then(loadMicrosoftAuth)}
                    className="text-emerald-100/70 hover:text-white underline underline-offset-2"
                  >
                    Sign out
                  </button>
                )}
              </div>
            ) : microsoftAuth.mode === 'entra-delegated' ? (
              <button
                onClick={startMicrosoftLogin}
                className="flex items-center gap-1.5 text-xs font-semibold bg-white/10 hover:bg-white/20 text-white rounded px-2.5 py-1 transition-colors"
              >
                <CalendarIcon size={13} /> Connect Microsoft
              </button>
            ) : microsoftAuth.mode === 'unconfigured' ? (
              <span className="text-[11px] text-amber-200/80">Outlook not configured</span>
            ) : null
          )}
          <button onClick={loadSchedule} title="Refresh from Outlook" className="text-white/70 hover:text-white">
            <RefreshCw size={16} className={scheduleLoading ? 'animate-spin' : ''} />
          </button>
          <Mail size={16} className="text-white/70 hover:text-white cursor-pointer" />
          <button
            onClick={() => setManageRepsOpen(true)}
            title="Manage rep directory (name, email/UPN, territory, zip)"
            className="text-white/70 hover:text-white"
          >
            <Users size={16} />
          </button>
        </div>
      </div>

      {/* Main App Container */}
      <div className="flex-1 flex flex-col overflow-hidden bg-[#0A1118]">

        {repsError && (
          <div className="bg-[#3a1414] border-b border-[#5c1414] px-4 py-2 flex items-center gap-2 text-rose-300 text-xs shrink-0">
            <AlertTriangle size={13} /> {repsError}
          </div>
        )}
        {!microsoftAuthLoading && microsoftAuth && !microsoftAuth.connected && microsoftAuth.error && (
          <div className="bg-[#2a2208] border-b border-[#5c4a14] px-4 py-2 flex items-center justify-between gap-3 text-amber-200 text-xs shrink-0">
            <div className="flex items-center gap-2">
              <AlertTriangle size={13} />
              <span>{microsoftAuth.error}</span>
            </div>
            {microsoftAuth.mode === 'entra-delegated' && (
              <button
                onClick={startMicrosoftLogin}
                className="shrink-0 bg-[#005a9e] hover:bg-[#0a6db6] text-white text-[11px] font-semibold px-2.5 py-1 rounded"
              >
                Sign in with Microsoft
              </button>
            )}
          </div>
        )}
        {scheduleError && (
          <div className="bg-[#3a1414] border-b border-[#5c1414] px-4 py-2 flex items-center justify-between gap-3 text-rose-300 text-xs shrink-0">
            <div className="flex items-center gap-2">
              <AlertTriangle size={13} /> {scheduleError}
            </div>
            {(scheduleError.includes('sign-in') || scheduleError.includes('permission') || scheduleError.includes('admin consent')) && microsoftAuth?.mode === 'entra-delegated' && (
              <button
                onClick={startMicrosoftLogin}
                className="shrink-0 bg-[#005a9e] hover:bg-[#0a6db6] text-white text-[11px] font-semibold px-2.5 py-1 rounded"
              >
                Reconnect Microsoft
              </button>
            )}
          </div>
        )}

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
              <MapIcon size={14} />
              Master Board
            </button>

            <div className="w-px h-6 bg-[#2a3441] mx-1 self-center"></div>

            {(reps ?? []).map(rep => (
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
                  <span className="text-[9px] text-[#ff6b35] font-mono -mt-0.5">{rep.territory} • {rep.zipPrefix}</span>
                )}
              </button>
            ))}
          </div>
        </div>

        {/* Toolbar */}
        <div className="bg-[#1a2333] py-2 px-4 flex items-center justify-between gap-4 border-b border-[#2a3441] shrink-0 flex-wrap">
          <div className="flex items-center gap-3">
            <div className="flex items-center gap-1 bg-[#0f1722] rounded border border-[#2a3441]">
              <button
                onClick={() => setWeekStart(d => { const n = new Date(d); n.setDate(n.getDate() - 7); return n; })}
                className="p-1.5 text-slate-400 hover:text-white"
              >
                <ChevronLeft size={14} />
              </button>
              <span className="text-xs font-mono text-slate-300 px-1 whitespace-nowrap">
                {fmtDate(days[0])} – {days[days.length - 1].toLocaleDateString('en-US', { month: 'short', day: 'numeric' })}
              </span>
              <button
                onClick={() => setWeekStart(d => { const n = new Date(d); n.setDate(n.getDate() + 7); return n; })}
                className="p-1.5 text-slate-400 hover:text-white"
              >
                <ChevronRight size={14} />
              </button>
            </div>

            {activeTab === 'master' && (
              <>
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
                    {territories.map(t => (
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
              </>
            )}
          </div>

          <Legend compact />
        </div>

        {/* Calendar Grid Container */}
        <div className="flex-1 overflow-auto bg-[#0A1118] relative no-scrollbar">

          {!reps && !repsError && (
            <div className="p-8 text-center text-slate-500 text-sm flex items-center justify-center gap-2">
              <Loader2 size={16} className="animate-spin" /> Loading rep directory…
            </div>
          )}

          {/* MASTER VIEW */}
          {reps && activeTab === 'master' && (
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
                    <div className="text-[10px] font-mono text-slate-400 mt-0.5">{rep.territory} • {rep.zipPrefix}</div>
                  </div>
                ))}

                {/* Grid Body — master board shows the first day of the visible week */}
                {TIME_SLOTS.map((minutes, ti) => (
                  <React.Fragment key={minutes}>
                    <div className="sticky left-0 z-10 bg-[#0A1118]/95 border-r border-[#1a2333] pr-3 py-2 flex items-center justify-end w-20">
                      <span className="text-[11px] font-mono font-medium text-slate-400">{TIME_LABELS[ti]}</span>
                    </div>

                    {filteredReps.map(rep => {
                      const slot = getSlot(rep.id, 0, minutes);
                      return (
                        <div key={`${rep.id}-${minutes}`} className="border-b border-r border-[#1a2333] p-1">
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
          {reps && activeTab !== 'master' && activeRep && (
            <div className="p-4 h-full flex flex-col">

              <div className="mb-4 flex items-start justify-between flex-wrap gap-3">
                <div>
                  <h2 className="text-xl font-bold text-white flex items-center gap-2">
                    {activeRep.name}'s Schedule
                  </h2>
                  <div className="flex items-center gap-2 mt-1">
                    <span className="bg-[#1a2333] text-slate-300 text-xs font-mono px-2 py-0.5 rounded border border-[#2a3441]">
                      Territory: {activeRep.territory}
                    </span>
                    <span className="bg-[#1a2333] text-slate-300 text-xs font-mono px-2 py-0.5 rounded border border-[#2a3441]">
                      Base Zip: {activeRep.zipPrefix}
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
                  {days.map(day => (
                    <div key={day.toDateString()} className="sticky top-0 z-10 bg-[#151e2b] border-b border-l border-[#2a3441] p-3 text-center">
                      <span className="text-sm font-bold text-slate-200">{day.toLocaleDateString('en-US', { weekday: 'long' })}</span>
                      <div className="text-[10px] text-slate-500 font-mono">{day.toLocaleDateString('en-US', { month: 'short', day: 'numeric' })}</div>
                    </div>
                  ))}

                  {/* Body */}
                  {TIME_SLOTS.map((minutes, ti) => (
                    <React.Fragment key={minutes}>
                      <div className="sticky left-0 z-10 bg-[#151e2b] border-b border-[#1a2333] pr-3 py-2 flex items-center justify-end">
                        <span className="text-[11px] font-mono font-medium text-slate-400">{TIME_LABELS[ti]}</span>
                      </div>

                      {days.map((day, dayIdx) => {
                        const slot = getSlot(activeRep.id, dayIdx, minutes);
                        return (
                          <div key={`${day.toDateString()}-${minutes}`} className="border-b border-l border-[#1a2333] p-1.5">
                            {renderSlot(slot, activeRep)}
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
      {modalSlot && modalRep && reps && (
        <InviteModal
          slot={modalSlot}
          rep={modalRep}
          reps={reps}
          daySlots={TIME_SLOTS.map(m => getSlot(modalSlot.repId, days.findIndex(d => d.toDateString() === modalSlot.date.toDateString()), m))}
          onClose={closeModal}
          onSave={(data, send) => handleSaveModal(modalSlot, data, send)}
          onDelete={() => handleDeleteModal(modalSlot)}
          saving={saving}
          saveError={saveError}
        />
      )}

      {/* Admin panel: fix a rep's directory info (esp. email/UPN) live */}
      {manageRepsOpen && reps && (
        <ManageRepsPanel
          reps={reps}
          onClose={() => setManageRepsOpen(false)}
          onSaved={(updatedRep) => {
            setReps((prev) => (prev ? prev.map((r) => (r.id === updatedRep.id ? updatedRep : r)) : prev));
            loadSchedule();
          }}
        />
      )}
    </div>
  );
}
