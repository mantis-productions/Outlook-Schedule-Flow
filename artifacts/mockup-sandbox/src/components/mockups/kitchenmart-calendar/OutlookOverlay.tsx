import React, { useState, useMemo } from 'react';
import { Search, Map, Filter, Clock, X, Check, RefreshCw, Mail, Calendar, Users, MoreHorizontal, ChevronDown } from 'lucide-react';

// --- Types ---
type SlotStatus = 'open' | 'booked' | 'empty';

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
}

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
        
        // Give reps some empty blocks, some open slots, some booked appointments
        if (rand > 0.6) {
          status = rand > 0.8 ? 'open' : 'booked';
        }
        
        slots[id] = { id, repId: rep.id, time, day, status };
      });
    });
  });
  return slots;
};

// --- Helper Components ---

export default function OutlookOverlay() {
  const [activeTab, setActiveTab] = useState<string>('master'); // 'master' | rep.id
  const [slots, setSlots] = useState<Record<string, SlotData>>(generateInitialSlots());
  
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

  const toggleSlotStatus = (id: string) => {
    setSlots(prev => {
      const slot = prev[id];
      const nextStatus: Record<SlotStatus, SlotStatus> = {
        'empty': 'open',
        'open': 'booked',
        'booked': 'empty'
      };
      return { ...prev, [id]: { ...slot, status: nextStatus[slot.status] } };
    });
  };

  const renderSlot = (slot: SlotData, rep: Rep) => {
    const isMaster = activeTab === 'master';
    
    // Colors
    // ORANGE = open (available)
    // LIGHT BLUE = booked (initial appointment)
    // EMPTY = neutral dark slate
    
    let bgClass = 'bg-[#1a2333] border-[#2a3441] hover:bg-[#202a3a] text-transparent'; // empty
    let borderClass = 'border-dashed';
    
    if (slot.status === 'open') {
      bgClass = 'bg-[#ff6b35] border-[#e85a25] hover:bg-[#ff8255] text-white shadow-[0_0_10px_rgba(255,107,53,0.3)]';
      borderClass = 'border-solid';
    } else if (slot.status === 'booked') {
      bgClass = 'bg-[#38bdf8] border-[#0284c7] hover:bg-[#7dd3fc] text-[#0f172a] shadow-[0_0_10px_rgba(56,189,248,0.3)]';
      borderClass = 'border-solid';
    }

    return (
      <div 
        key={slot.id}
        onClick={() => toggleSlotStatus(slot.id)}
        className={`relative h-12 w-full border ${borderClass} rounded-sm cursor-pointer transition-colors duration-150 flex items-center justify-center p-1 group overflow-hidden ${bgClass}`}
      >
        {slot.status !== 'empty' && (
          <div className="flex flex-col items-center justify-center w-full leading-tight font-sans tracking-tight">
            <span className={`text-[10px] font-bold ${slot.status === 'booked' ? 'text-slate-800' : 'text-white'} truncate w-full text-center uppercase`}>
              {rep.name}
            </span>
            <div className={`flex items-center gap-1 text-[9px] font-mono mt-0.5 ${slot.status === 'booked' ? 'text-slate-700' : 'text-orange-100'}`}>
              <span className="font-semibold">{rep.territory}</span>
              <span className="opacity-50">•</span>
              <span>{rep.zip}</span>
            </div>
          </div>
        )}
        
        {/* Hover Affordance */}
        <div className={`absolute inset-0 bg-black/40 flex items-center justify-center opacity-0 group-hover:opacity-100 transition-opacity backdrop-blur-[1px]`}>
          <div className="flex items-center gap-1 text-white text-[10px] font-medium bg-black/60 px-2 py-1 rounded-full">
            <RefreshCw size={10} className="text-white" />
            <span>Cycle</span>
          </div>
        </div>
      </div>
    );
  };

  return (
    <div className="w-full h-[100dvh] flex flex-col font-sans bg-[#0A1118] text-slate-300 overflow-hidden selection:bg-orange-500/30">
      
      {/* Fake Outlook Chrome */}
      <div className="h-10 bg-[#005a9e] flex items-center px-4 justify-between shrink-0 select-none border-b border-[#004a80]">
        <div className="flex items-center gap-4">
          <div className="flex gap-1.5">
            <div className="w-2 h-2 rounded-full bg-white/20"></div>
            <div className="w-2 h-2 rounded-full bg-white/20"></div>
            <div className="w-2 h-2 rounded-full bg-white/20"></div>
            <div className="w-2 h-2 rounded-full bg-white/20"></div>
            <div className="w-2 h-2 rounded-full bg-white/20"></div>
            <div className="w-2 h-2 rounded-full bg-white/20"></div>
            <div className="w-2 h-2 rounded-full bg-white/20"></div>
            <div className="w-2 h-2 rounded-full bg-white/20"></div>
            <div className="w-2 h-2 rounded-full bg-white/20"></div>
          </div>
          <div className="flex items-center gap-2 text-white text-sm font-medium">
            <Calendar size={16} />
            <span>KitchenMart Dispatch</span>
          </div>
        </div>
        <div className="flex items-center gap-3">
          <Mail size={16} className="text-white/70 hover:text-white cursor-pointer" />
          <Calendar size={16} className="text-white/70 hover:text-white cursor-pointer" />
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
          <div className="bg-[#1a2333] py-2 px-4 flex items-center justify-between border-b border-[#2a3441] shrink-0">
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

            <div className="flex items-center gap-4 text-xs font-medium">
              <div className="flex items-center gap-1.5">
                <div className="w-2.5 h-2.5 rounded-sm bg-[#ff6b35] shadow-[0_0_8px_rgba(255,107,53,0.5)]"></div>
                <span className="text-slate-300">Open Slot</span>
              </div>
              <div className="flex items-center gap-1.5">
                <div className="w-2.5 h-2.5 rounded-sm bg-[#38bdf8] shadow-[0_0_8px_rgba(56,189,248,0.5)]"></div>
                <span className="text-slate-300">Booked Appt</span>
              </div>
            </div>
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
                      const slotId = `${rep.id}-Monday-${time}`; // Master defaults to Today (Monday)
                      const slot = slots[slotId] || { id: slotId, repId: rep.id, time, day: 'Monday', status: 'empty' };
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
              
              <div className="mb-4 flex items-center justify-between">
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
                
                <div className="flex items-center gap-4 text-xs font-medium bg-[#1a2333] px-3 py-1.5 rounded-full border border-[#2a3441]">
                  <div className="flex items-center gap-1.5">
                    <div className="w-2.5 h-2.5 rounded-sm bg-[#ff6b35]"></div>
                    <span className="text-slate-300">Open Slot</span>
                  </div>
                  <div className="flex items-center gap-1.5">
                    <div className="w-2.5 h-2.5 rounded-sm bg-[#38bdf8]"></div>
                    <span className="text-slate-300">Booked</span>
                  </div>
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
                        const slotId = `${activeTab}-${day}-${time}`;
                        const slot = slots[slotId] || { id: slotId, repId: activeTab, time, day, status: 'empty' };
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
    </div>
  );
}
