import React, { useEffect, useState } from 'react';
import { motion } from 'motion/react';
import { 
  Bus, 
  ArrowRight, 
  Sparkles, 
  Activity, 
  Shield, 
  Cpu, 
  TrendingUp, 
  Settings, 
  Database,
  Satellite,
  BarChart2,
  Clock
} from 'lucide-react';

interface LandingPageProps {
  onStart: () => void;
}

export const LandingPage: React.FC<LandingPageProps> = ({ onStart }) => {
  const [systemTime, setSystemTime] = useState(new Date());
  
  useEffect(() => {
    const timer = setInterval(() => {
      setSystemTime(new Date());
    }, 1000);
    return () => clearInterval(timer);
  }, []);

  // Safe client-side format
  const formattedTime = systemTime.toLocaleTimeString('pt-BR', {
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
    hour12: false
  });

  const formattedDate = systemTime.toLocaleDateString('pt-BR', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric'
  });

  return (
    <div className="relative min-h-screen w-full bg-[#030712] text-slate-100 flex flex-col justify-between overflow-hidden font-sans select-none">
      
      {/* 1. SCIFI HIGH-TECH AMBIECE BACKDROP (Animated Video Loop Look) */}
      <div className="absolute inset-0 pointer-events-none z-0">
        {/* Futuristic glowing geometric grid */}
        <div 
          className="absolute inset-0 bg-[#030712] opacity-80"
          style={{
            backgroundImage: `
              linear-gradient(rgba(16, 185, 129, 0.03) 1px, transparent 1px),
              linear-gradient(90deg, rgba(16, 185, 129, 0.03) 1px, transparent 1px)
            `,
            backgroundSize: '40px 40px'
          }}
        />

        {/* Dynamic scanning laser horizontal line */}
        <div className="absolute w-full h-[1.5px] bg-gradient-to-r from-transparent via-[#10B981]/40 to-transparent top-0 animate-[scan_6s_infinite_linear]" />
        
        {/* Animated Neon Blobs (Pulsing Orbs) */}
        <div className="absolute top-[20%] left-[10%] w-96 h-96 rounded-full bg-emerald-500/10 blur-[80px] animate-[pulse_8s_infinite]" />
        <div className="absolute bottom-[20%] right-[10%] w-[450px] h-[450px] rounded-full bg-cyan-500/10 blur-[100px] animate-[pulse_12s_infinite]" />
        <div className="absolute top-[50%] left-[50%] -translate-x-1/2 -translate-y-1/2 w-[550px] h-[550px] rounded-full bg-purple-500/5 blur-[120px] animate-[pulse_10s_infinite_ease-in-out]" />

        {/* Subtle matrix dots particle effect */}
        <div className="absolute inset-0 bg-[radial-gradient(rgba(16,185,129,0.08)_1px,transparent_1px)] [background-size:24px_24px] opacity-60" />
      </div>

      {/* 2. HEADER BAR (System Status & Clock) */}
      <header className="relative z-10 w-full px-6 py-4 md:px-12 flex justify-between items-center border-b border-emerald-500/10 bg-slate-950/40 backdrop-blur-md">
        <div className="flex items-center gap-2">
          <div className="h-2 w-2 rounded-full bg-emerald-500 animate-pulse shadow-[0_0_8px_#10B981]" />
          <span className="text-[10px] font-mono tracking-widest text-emerald-400 uppercase font-bold">
            UNI FLEET CONTROL · INTEGRATED SYSTEM
          </span>
        </div>
        
        {/* Clock & Telemetry */}
        <div className="flex items-center gap-6 text-right font-mono">
          <div className="hidden sm:block">
            <span className="text-[9px] block text-slate-500 text-right">BANCO DE DADOS</span>
            <span className="text-[10px] text-cyan-400 font-bold flex items-center gap-1">
              <Database size={10} /> CONECTADO (SQLITE)
            </span>
          </div>
          <div>
            <span className="text-[9px] block text-slate-500 text-right">{formattedDate}</span>
            <span className="text-sm font-semibold tracking-wider text-slate-200 flex items-center gap-1 justify-end">
              <Clock size={12} className="text-emerald-400" />
              {formattedTime}
            </span>
          </div>
        </div>
      </header>

      {/* 3. CENTER HERO CONSOLE */}
      <main className="relative z-10 flex-1 max-w-7xl mx-auto w-full px-6 flex flex-col items-center justify-center py-8">
        
        {/* Visual telemetry side decorations */}
        <div className="absolute left-6 top-1/2 -translate-y-1/2 hidden xl:flex flex-col gap-6 text-[11px] font-mono text-slate-500/80 border-l border-slate-800/60 pl-4">
          <div className="space-y-1">
            <p className="text-xs text-emerald-400 font-bold tracking-wider">SYSTEM METRICS</p>
            <p>LATENCY: 12ms</p>
            <p>DB SYNC RATE: 100%</p>
            <p>FROTA ATIVA: 284 VEÍCULOS</p>
          </div>
          <div className="space-y-1">
            <p className="text-xs text-cyan-400 font-bold tracking-wider">OPERATIONAL STATS</p>
            <p>CONSUMO MÉDIO: 4.12 KM/L</p>
            <p>MAINTENANCE ALERTS: 0</p>
            <p>LITROS MONITORADOS: 4.2M</p>
          </div>
        </div>

        <div className="absolute right-6 top-1/2 -translate-y-1/2 hidden xl:flex flex-col gap-6 text-[11px] font-mono text-slate-500/80 border-r border-slate-800/60 pr-4 text-right">
          <div className="space-y-1">
            <p className="text-xs text-purple-400 font-bold tracking-wider">NODE STATUS</p>
            <p>ONLINE TERMINAL: CC-01</p>
            <p>ONEDRIVE HOST: MICROSOFT</p>
            <p>INTEGRATION: SYNC SERVER</p>
          </div>
          <div className="space-y-1">
            <p className="text-xs text-amber-400 font-bold tracking-wider">INTERFACE CAPABILITIES</p>
            <p>EXECUTIVE DASHBOARDS</p>
            <p>MAINTENANCE WORKLOGS</p>
            <p>DAX/POWER BI METERS</p>
          </div>
        </div>

        {/* Central Card */}
        <motion.div 
          initial={{ opacity: 0, y: 30 }}
          animate={{ opacity: 1, y: 0 }}
          transition={{ duration: 1, ease: "easeOut" }}
          className="w-full max-w-2xl bg-slate-950/65 border border-emerald-500/20 rounded-3xl p-8 md:p-12 text-center backdrop-blur-xl relative shadow-[0_25px_60px_-15px_rgba(3,7,18,0.9),0_0_40px_rgba(16,185,129,0.05)]"
        >
          
          {/* Animated corner framing */}
          <div className="absolute top-0 left-0 w-8 h-8 border-t-2 border-l-2 border-emerald-500/40 rounded-tl-3xl pointer-events-none" />
          <div className="absolute top-0 right-0 w-8 h-8 border-t-2 border-r-2 border-emerald-500/40 rounded-tr-3xl pointer-events-none" />
          <div className="absolute bottom-0 left-0 w-8 h-8 border-b-2 border-l-2 border-emerald-500/40 rounded-bl-3xl pointer-events-none" />
          <div className="absolute bottom-0 right-0 w-8 h-8 border-b-2 border-r-2 border-emerald-500/40 rounded-br-3xl pointer-events-none" />

          {/* SYSTEM EMBLEM LOGO - "UNI = Viação UNI" */}
          <div className="mb-8 flex flex-col items-center">
            
            {/* Holographic Glowing Ring with Icon inside */}
            <div className="relative mb-6">
              <div className="absolute inset-0 bg-[#10B981] opacity-20 rounded-full blur-xl scale-125" />
              <div className="absolute inset-0 bg-cyan-400 opacity-25 rounded-full blur-2xl scale-150 animate-pulse" />
              
              <div className="relative border-2 border-emerald-500/30 bg-[#090d16] rounded-full p-4 w-28 h-28 flex items-center justify-center shadow-[0_0_35px_rgba(16,185,129,0.25)] overflow-hidden group">
                <div className="absolute inset-[-100%] bg-[conic-gradient(from_0deg,#10b981,#06b6d4,#8b5cf6,#10b981)] opacity-35 group-hover:opacity-65 animate-[spin_5s_infinite_linear]" />
                <div className="absolute inset-[3px] bg-slate-950 rounded-full flex items-center justify-center p-3">
                  <motion.img
                    src="https://raw.githubusercontent.com/Buenotec/Logo_UNI/refs/heads/main/logo_uni.png"
                    alt="Viação UNI Logo"
                    className="w-20 h-20 object-contain filter drop-shadow-[0_0_8px_rgba(16,185,129,0.5)]"
                    animate={{ scale: [1, 1.06, 1] }}
                    transition={{ duration: 4, ease: "easeInOut", repeat: Infinity }}
                  />
                </div>
              </div>

              {/* Orbital satellite ring */}
              <div className="absolute inset-x-[-15px] top-[12px] h-[72px] border border-cyan-400/20 rounded-full rotate-[15deg] pointer-events-none animate-[spin_10s_linear_infinite]" />
              <div className="absolute inset-x-[12px] top-[-10px] h-[100px] border border-emerald-500/10 rounded-full rotate-[-45deg] pointer-events-none animate-[spin_15s_linear_infinite_reverse]" />
            </div>

            {/* Glowing Main Wordmark */}
            <motion.div
              initial={{ scale: 0.95, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              transition={{ delay: 0.2, duration: 0.6 }}
              className="text-center relative"
            >
              <h1 className="text-5xl md:text-6xl font-black tracking-tight bg-clip-text text-transparent bg-gradient-to-r from-emerald-400 via-teal-300 to-cyan-400 font-sans">
                UNI
              </h1>
              
              <div className="h-[2px] w-48 bg-gradient-to-r from-transparent via-emerald-500/50 to-transparent mx-auto mt-2 mb-3" />
              
              <h2 className="text-xl md:text-2xl font-bold tracking-[0.25em] text-slate-200 uppercase font-sans">
                Viação <span className="text-emerald-400">UNI</span>
              </h2>
              
              <span className="text-xs text-slate-400 font-mono tracking-widest mt-1 block uppercase">
                Sistema Operacional e Monitoramento de Frota
              </span>
            </motion.div>
          </div>

          <p className="text-sm md:text-base text-slate-300 font-medium max-w-md mx-auto mb-10 leading-relaxed">
            Plataforma corporativa de análise de rendimento de combustível, controle de manutenção e desempenho quantitativo de quilometragem.
          </p>

          {/* GLOWING NEON BUTTON - "INICIAR SISTEMA..." */}
          <div className="flex justify-center flex-col items-center gap-3">
            <motion.button
              onClick={onStart}
              whileHover={{ scale: 1.05 }}
              whileTap={{ scale: 0.98 }}
              className="relative group px-12 py-5 bg-gradient-to-r from-emerald-500 via-teal-500 to-emerald-600 rounded-2xl text-base font-black tracking-widest text-slate-950 uppercase select-none cursor-pointer transition-all duration-300"
              style={{
                boxShadow: '0 0 25px rgba(16, 185, 129, 0.4), inset 0 2px 4px rgba(255, 255, 255, 0.3)'
              }}
            >
              {/* Pulsing neon outer rings */}
              <div className="absolute -inset-[3px] rounded-[18px] bg-gradient-to-r from-cyan-400 via-emerald-400 to-blue-500 opacity-40 blur-[4px] group-hover:opacity-80 transition-opacity duration-300" />
              <div className="absolute -inset-[6px] rounded-[22px] bg-emerald-500/20 blur-[10px] group-hover:opacity-100 transition-opacity duration-300" />
              
              {/* Dynamic light flow animation path */}
              <div className="absolute inset-0 w-full h-full bg-[linear-gradient(120deg,rgba(255,255,255,0)_30%,rgba(255,255,255,0.48)_40%,rgba(255,255,255,0)_50%)] bg-[length:200%_100%] animate-[shimmer_2s_infinite] rounded-2xl" />

              <span className="relative z-10 flex items-center justify-center gap-3 text-slate-950 font-black">
                Iniciar Sistema
                <ArrowRight className="w-5 h-5 stroke-[3] group-hover:translate-x-1.5 transition-transform duration-300" />
              </span>
            </motion.button>
            
            {/* Status indicator */}
            <span className="text-[10px] text-slate-500 font-mono mt-1 flex items-center gap-1.5 justify-center">
              <span className="h-2 w-2 rounded-full bg-[#10B981] animate-ping" />
              TEMPO REAL · DESEMPENHO ATUALIZADO
            </span>
          </div>

        </motion.div>
      </main>

      {/* 4. FOOTER INFO */}
      <footer className="relative z-10 w-full px-6 py-6 md:px-12 flex flex-col md:flex-row justify-between items-center bg-slate-950/60 backdrop-blur-md border-t border-emerald-500/10 gap-4">
        
        {/* Core items list */}
        <div className="flex flex-wrap gap-6 text-[11px] font-semibold text-slate-400 tracking-wider">
          <div className="flex items-center gap-1.5">
            <Activity size={12} className="text-emerald-400" />
            <span>MÁXIMA PERFORMANCE</span>
          </div>
          <div className="flex items-center gap-1.5">
            <Shield size={12} className="text-[#06B6D4]" />
            <span>SEGURANÇA DE DADOS</span>
          </div>
          <div className="flex items-center gap-1.5">
            <Satellite size={12} className="text-purple-400" />
            <span>TECNOLOGIA INTEGRADA</span>
          </div>
        </div>

        {/* copyright */}
        <div className="text-[10px] font-mono text-slate-500 text-center md:text-right">
          © 2026 Viação UNI · Fleet Control Operations v4.2.0 · All rights reserved.
        </div>
      </footer>

      {/* Injecting keyframe animations directly to page */}
      <style>{`
        @keyframes scan {
          0% { top: 0%; }
          50% { top: 100%; }
          100% { top: 0%; }
        }
        @keyframes shimmer {
          0% { background-position: -200% 0; }
          100% { background-position: 200% 0; }
        }
      `}</style>
    </div>
  );
};
