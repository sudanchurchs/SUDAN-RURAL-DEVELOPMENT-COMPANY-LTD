import { useEffect, useRef, useState } from 'react';
import {
  ChevronDown,
  ChevronUp,
  Loader2,
  Mic,
  MicOff,
  Send,
  Volume2,
  VolumeX,
} from 'lucide-react';
import type { AssistantMessage } from '../types/finance';

interface SmartAssistantBarProps {
  messages: AssistantMessage[];
  isLoading: boolean;
  onSendCommand: (text: string) => Promise<void>;
}

interface SpeechRecognitionInstance {
  lang: string;
  continuous: boolean;
  interimResults: boolean;
  onresult: ((ev: { results: ArrayLike<ArrayLike<{ transcript: string }>> }) => void) | null;
  onerror: (() => void) | null;
  onend: (() => void) | null;
  start: () => void;
  stop: () => void;
}

export function SmartAssistantBar({
  messages,
  isLoading,
  onSendCommand,
}: SmartAssistantBarProps) {
  const [input, setInput] = useState('');
  const [expanded, setExpanded] = useState(false);
  const [listening, setListening] = useState(false);
  const [ttsEnabled, setTtsEnabled] = useState(false);
  const [speechError, setSpeechError] = useState('');
  const recRef = useRef<SpeechRecognitionInstance | null>(null);
  const lastSpokenIdRef = useRef<string>('');

  // Optional Text-to-Speech summary when a new assistant reply arrives
  useEffect(() => {
    if (!ttsEnabled || typeof window === 'undefined' || !('speechSynthesis' in window)) return;
    const last = messages[messages.length - 1];
    if (!last || last.role !== 'assistant' || last.id === lastSpokenIdRef.current) return;
    lastSpokenIdRef.current = last.id;
    try {
      window.speechSynthesis.cancel();
      const utter = new SpeechSynthesisUtterance(last.text);
      utter.lang = 'ar-SA';
      utter.rate = 1.0;
      window.speechSynthesis.speak(utter);
    } catch {
      // ignore speech synthesis errors silently
    }
  }, [messages, ttsEnabled]);

  const toggleMic = () => {
    setSpeechError('');
    if (listening && recRef.current) {
      recRef.current.stop();
      setListening(false);
      return;
    }

    const win = window as unknown as {
      SpeechRecognition?: new () => SpeechRecognitionInstance;
      webkitSpeechRecognition?: new () => SpeechRecognitionInstance;
    };
    const SR = win.SpeechRecognition || win.webkitSpeechRecognition;
    if (!SR) {
      setSpeechError('المتصفح الحالي لا يدعم الإدخال الصوتي المباشر — يرجى استخدام متصفح Chrome أو الكتابة نصياً.');
      return;
    }

    try {
      const rec = new SR();
      rec.lang = 'ar-SD';
      rec.continuous = false;
      rec.interimResults = false;
      rec.onresult = (ev) => {
        const transcript = ev.results?.[0]?.[0]?.transcript || '';
        if (transcript.trim()) {
          setInput((prev) => (prev ? `${prev} ${transcript}` : transcript));
          void onSendCommand(transcript.trim());
          setExpanded(true);
        }
      };
      rec.onerror = () => {
        setListening(false);
        setSpeechError('تعذر التقاط الصوت — تأكد من منح إذن الميكروفون للمتصفح.');
      };
      rec.onend = () => {
        setListening(false);
      };
      recRef.current = rec;
      setListening(true);
      rec.start();
    } catch {
      setListening(false);
      setSpeechError('تعذر تشغيل الميكروفون.');
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = input.trim();
    if (!trimmed || isLoading) return;
    setInput('');
    setExpanded(true);
    await onSendCommand(trimmed);
  };

  const quickExamples = [
    'حوّل قائمة الدخل إلى رواجع شهرية وصدّرها إكسل',
    'ارفع نسبة الزيادة في جدول 2027 إلى 12% وأعد حساب العنصر البشري',
    'أضف عمود بدل اتصالات بقيمة 15000 لكل موظفي الولاية الشمالية',
    'قارن بين إجمالي مرتبات الولاية الشمالية ونهر النيل واشرح الفرق',
  ];

  return (
    <div className="no-print sticky bottom-0 z-30 bg-white/95 backdrop-blur border-t border-slate-200 px-3 sm:px-6 py-2.5">
      <div className="max-w-[1440px] mx-auto">
        {/* Expandable Response History */}
        {expanded && (
          <div className="mb-2.5 bg-slate-50 border border-slate-200 rounded-xl max-h-56 overflow-y-auto p-3 space-y-2.5">
            <div className="flex items-center justify-between pb-1.5 border-b border-slate-200">
              <span className="text-xs font-bold text-[#0B1F3A]">سجل أوامر المساعد الذكي</span>
              <button
                type="button"
                onClick={() => setExpanded(false)}
                className="text-xs text-slate-500 hover:text-[#0B1F3A] flex items-center gap-1 cursor-pointer"
              >
                <ChevronDown className="w-4 h-4" />
                <span>تصغير</span>
              </button>
            </div>
            {messages.length === 0 ? (
              <div className="text-xs text-slate-500 space-y-2">
                <p>اطلب أي إجراء بالصوت أو النص لتنفيذه فوراً داخل الجداول والتقارير:</p>
                <div className="flex flex-wrap gap-1.5">
                  {quickExamples.map((ex) => (
                    <button
                      key={ex}
                      type="button"
                      onClick={() => void onSendCommand(ex)}
                      className="px-2.5 py-1 rounded-md bg-white border border-slate-200 text-[#0B1F3A] hover:border-[#C89B3C] cursor-pointer text-[11px]"
                    >
                      {ex}
                    </button>
                  ))}
                </div>
              </div>
            ) : (
              messages.map((m) => (
                <div
                  key={m.id}
                  className={`text-xs rounded-lg px-3 py-2 ${
                    m.role === 'user'
                      ? 'bg-[#0B1F3A] text-white mr-8'
                      : m.error
                        ? 'bg-[#FEF2F2] text-[#DC2626] border border-red-200 ml-8'
                        : 'bg-white text-[#0B1F3A] border border-slate-200 ml-8'
                  }`}
                >
                  <div className="font-medium leading-relaxed">{m.text}</div>
                  {m.actionsExecuted && m.actionsExecuted.length > 0 && (
                    <ul className="mt-1.5 pt-1.5 border-t border-slate-100 text-[11px] text-[#047857] space-y-0.5">
                      {m.actionsExecuted.map((a, i) => (
                        <li key={i}>• {a}</li>
                      ))}
                    </ul>
                  )}
                </div>
              ))
            )}
          </div>
        )}

        {speechError && (
          <div className="mb-1.5 text-[11px] text-[#DC2626] font-medium">{speechError}</div>
        )}

        {/* Persistent Command Input Row */}
        <form onSubmit={handleSubmit} className="flex items-center gap-2">
          <button
            type="button"
            onClick={() => setExpanded((e) => !e)}
            className="p-2 rounded-lg text-slate-500 hover:bg-slate-100 hover:text-[#0B1F3A] shrink-0 cursor-pointer"
            aria-label={expanded ? 'إخفاء سجل المساعد' : 'عرض سجل المساعد'}
            title="سجل الأوامر"
          >
            {expanded ? <ChevronDown className="w-4 h-4" /> : <ChevronUp className="w-4 h-4" />}
          </button>

          <button
            type="button"
            onClick={toggleMic}
            className={`p-2 rounded-lg shrink-0 transition-colors cursor-pointer ${
              listening
                ? 'bg-[#DC2626] text-white'
                : 'bg-[#F8F0DC] text-[#0B1F3A] hover:bg-[#f0e2be]'
            }`}
            aria-label={listening ? 'إيقاف الاستماع الصوتي' : 'أمر صوتي بالعربية'}
            title={listening ? 'جاري الاستماع...' : 'تحدث بالعربية'}
          >
            {listening ? <MicOff className="w-4 h-4" /> : <Mic className="w-4 h-4" />}
          </button>

          <input
            type="text"
            value={input}
            onChange={(e) => setInput(e.target.value)}
            placeholder="اكتب أو تحدث بأي أمر مالي (مثلاً: ارفع النسبة إلى 12%، أضف بدل اتصالات 15000 للشمالية، صدّر المسار 1 إكسل...)"
            aria-label="شريط أوامر المساعد الذكي"
            className="flex-1 min-w-0 px-3.5 py-2 text-xs sm:text-sm bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#C89B3C]"
          />

          <button
            type="button"
            onClick={() => setTtsEnabled((v) => !v)}
            className={`hidden sm:flex p-2 rounded-lg shrink-0 transition-colors cursor-pointer ${
              ttsEnabled ? 'bg-[#ECFDF5] text-[#047857]' : 'text-slate-400 hover:bg-slate-100'
            }`}
            aria-label={ttsEnabled ? 'إيقاف قراءة الرد صوتياً' : 'تشغيل قراءة الرد صوتياً'}
            title={ttsEnabled ? 'القراءة الصوتية مفعلة' : 'تفعيل قراءة الرد صوتياً'}
          >
            {ttsEnabled ? <Volume2 className="w-4 h-4" /> : <VolumeX className="w-4 h-4" />}
          </button>

          <button
            type="submit"
            disabled={isLoading || !input.trim()}
            className="px-3.5 py-2 rounded-lg bg-[#0B1F3A] text-white text-xs font-bold hover:bg-[#122E53] disabled:opacity-50 flex items-center gap-1.5 shrink-0 cursor-pointer whitespace-nowrap"
          >
            {isLoading ? <Loader2 className="w-4 h-4 animate-spin" /> : <Send className="w-3.5 h-3.5" />}
            <span className="hidden sm:inline">تنفيذ</span>
          </button>
        </form>
      </div>
    </div>
  );
}
