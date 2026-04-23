import { useState, useRef, useEffect } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import { Settings, Play, Trophy, ArrowRight, Zap, RefreshCcw, Save, BookOpen, AlertCircle, CheckCircle2, XCircle, Battery, Lightbulb, Gamepad2, Heart, Clock, Skull } from 'lucide-react';
import confetti from 'canvas-confetti';

const APPS_SCRIPT_CODE = `// Arahan untuk Cikgu:
// 1. Pergi ke Google Sheets -> Extensions -> Apps Script
// 2. Salin dan tampal kod ini.
// 3. Klik Deploy -> New Deployment -> Pilih 'Web app'.
//    - Execute as: Me
//    - Who has access: Anyone
// 4. Salin 'Web app URL' dan masukkan ke dalam ruangan tetapan di aplikasi ini.

function doPost(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  // Masukkan tajuk jika kosong
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Timestamp", "Nama Murid", "Tingkatan/Kelas", "Markah", "Jumlah Soalan"]);
  }
  
  var data = JSON.parse(e.postData.contents);
  sheet.appendRow([
    new Date(), 
    data.name, 
    data.kelas, 
    data.score, 
    data.totalQuestions
  ]);
  
  return ContentService.createTextOutput(JSON.stringify({"result": "success"}))
    .setMimeType(ContentService.MimeType.JSON);
}

// Untuk membenarkan CORS OPTIONS request
function doOptions(e) {
  return ContentService.createTextOutput("")
    .setMimeType(ContentService.MimeType.JSON)
    .setHeader("Access-Control-Allow-Origin", "*")
    .setHeader("Access-Control-Allow-Methods", "POST, OPTIONS")
    .setHeader("Access-Control-Allow-Headers", "Content-Type");
}`;

type Question = {
  id: number;
  text: string;
  type: 'V' | 'I' | 'R'; // What to calculate: Voltan, Arus, Rintangan
  options: number[];
  correctAnswer: number;
  explanation: string;
  unit: string;
};

const questions: Question[] = [
  {
    id: 1,
    text: "Lampu LED kecil di dalam mainan adik menggunakan arus 2A. Rintangannya ialah 3Ω. Berapakah nilai Voltan (V)?",
    type: 'V',
    options: [1, 5, 6, 12],
    correctAnswer: 6,
    explanation: "Formula: V = I × R. 2A × 3Ω = 6V.",
    unit: 'V'
  },
  {
    id: 2,
    text: "Kipas mainan disambungkan kepada bateri 9V. Jika rintangan motor kipas ialah 3Ω, berapakah nilai Arus (I)?",
    type: 'I',
    options: [3, 6, 12, 27],
    correctAnswer: 3,
    explanation: "Formula: I = V ÷ R. 9V ÷ 3Ω = 3A.",
    unit: 'A'
  },
  {
    id: 3,
    text: "Sebuah litar radio ringkas menggunakan bateri 12V dan menarik arus 4A. Berapakah Rintangan (R) pada litar tersebut?",
    type: 'R',
    options: [3, 8, 16, 48],
    correctAnswer: 3,
    explanation: "Formula: R = V ÷ I. 12V ÷ 4A = 3Ω.",
    unit: 'Ω'
  },
  {
    id: 4,
    text: "Muthu menghidupkan jam loceng yang mempunyai rintangan 4Ω dengan bateri. Jika arus yang mengalir ialah 2A, cari Voltan (V).",
    type: 'V',
    options: [2, 6, 8, 16],
    correctAnswer: 8,
    explanation: "Formula: V = I × R. 2A × 4Ω = 8V.",
    unit: 'V'
  },
  {
    id: 5,
    text: "Bateri kereta 12V dipasang pada sebiji lampu mentol yang perlukan rintangan 6Ω. Berapakah Arus (I) lampu tersebut?",
    type: 'I',
    options: [2, 6, 18, 72],
    correctAnswer: 2,
    explanation: "Formula: I = V ÷ R. 12V ÷ 6Ω = 2A.",
    unit: 'A'
  },
  {
    id: 6,
    text: "Sebuah litar loceng rumah guna bateri 10V dan menarik arus 5A. Cari nilai Rintangan (R).",
    type: 'R',
    options: [2, 5, 15, 50],
    correctAnswer: 2,
    explanation: "Formula: R = V ÷ I. 10V ÷ 5A = 2Ω.",
    unit: 'Ω'
  },
  {
    id: 7,
    text: "Sebuah perintang mempunyai nilai 5Ω. Jika arus 3A lalu padanya, berapakah Voltan (V)?",
    type: 'V',
    options: [2, 8, 15, 20],
    correctAnswer: 15,
    explanation: "Formula: V = I × R. 3A × 5Ω = 15V.",
    unit: 'V'
  },
  {
    id: 8,
    text: "Litar alat kawalan jauh TV menggunakan bekalan 6V. Jika perintangnya adalah 2Ω, hitung Arus (I).",
    type: 'I',
    options: [3, 4, 8, 12],
    correctAnswer: 3,
    explanation: "Formula: I = V ÷ R. 6V ÷ 2Ω = 3A.",
    unit: 'A'
  },
  {
    id: 9,
    text: "Mentol lampu picit guna bateri 8V dan arus 4A terhasil. Berapakah angka Rintangan (R)?",
    type: 'R',
    options: [2, 4, 12, 32],
    correctAnswer: 2,
    explanation: "Formula: R = V ÷ I. 8V ÷ 4A = 2Ω.",
    unit: 'Ω'
  },
  {
    id: 10,
    text: "Motor robot projek sekolah kamu ada arus 5A dan rintangan 2Ω. Berapakah Voltan (V) bateri yang mesti digunakan?",
    type: 'V',
    options: [3, 7, 10, 25],
    correctAnswer: 10,
    explanation: "Formula: V = I × R. 5A × 2Ω = 10V.",
    unit: 'V'
  }
];

export default function App() {
  const [gameState, setGameState] = useState<'START' | 'PLAYING' | 'END'>('START');
  // studentName and studentClass are kept but we will set them to default 'Pemain' / 'Anon' if empty.
  const [studentName, setStudentName] = useState('Pemain 1');
  const [studentClass, setStudentClass] = useState('Anon');
  const [currentQuestionIdx, setCurrentQuestionIdx] = useState(0);
  const [score, setScore] = useState(0);
  const [selectedAnswer, setSelectedAnswer] = useState<number | null>(null);
  const [isAnswered, setIsAnswered] = useState(false);
  const [showSettings, setShowSettings] = useState(false);
  const [webhookUrl, setWebhookUrl] = useState(() => localStorage.getItem('OhmSheetsWebhookUrl') || '');
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [submitSuccess, setSubmitSuccess] = useState<boolean | null>(null);

  // New state for Mario style
  const [lives, setLives] = useState(3);
  const [timeLeft, setTimeLeft] = useState(120);
  const [isGameOver, setIsGameOver] = useState(false);

  // Timer Effect
  useEffect(() => {
    let timer: number;
    if (gameState === 'PLAYING' && !isAnswered && !showSettings && timeLeft > 0) {
      timer = window.setInterval(() => {
        setTimeLeft(prev => {
          if (prev <= 1) {
            clearInterval(timer);
            handleAnswer(null); // time's up = wrong answer
            return 0;
          }
          return prev - 1;
        });
      }, 1000);
    }
    return () => clearInterval(timer);
  }, [gameState, isAnswered, showSettings, timeLeft]);

  const audioCtxRef = useRef<AudioContext | null>(null);

  // Initialize Web Audio on user first interaction
  const initAudio = () => {
    if (!audioCtxRef.current) {
      const AudioContext = window.AudioContext || (window as any).webkitAudioContext;
      audioCtxRef.current = new AudioContext();
    }
  };

  const playSound = (type: 'correct' | 'wrong' | 'gameover') => {
    if (!audioCtxRef.current) return;
    const ctx = audioCtxRef.current;
    if (ctx.state === 'suspended') ctx.resume();

    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.connect(gain);
    gain.connect(ctx.destination);

    if (type === 'correct') {
      osc.type = 'sine';
      osc.frequency.setValueAtTime(600, ctx.currentTime);
      osc.frequency.exponentialRampToValueAtTime(1200, ctx.currentTime + 0.1);
      gain.gain.setValueAtTime(0.3, ctx.currentTime);
      gain.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.3);
      osc.start();
      osc.stop(ctx.currentTime + 0.3);
    } else if (type === 'wrong') {
      osc.type = 'sawtooth';
      osc.frequency.setValueAtTime(150, ctx.currentTime);
      osc.frequency.exponentialRampToValueAtTime(80, ctx.currentTime + 0.3);
      gain.gain.setValueAtTime(0.3, ctx.currentTime);
      gain.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.3);
      osc.start();
      osc.stop(ctx.currentTime + 0.3);
    } else if (type === 'gameover') {
      osc.type = 'square';
      osc.frequency.setValueAtTime(150, ctx.currentTime);
      osc.frequency.setValueAtTime(100, ctx.currentTime + 0.2);
      osc.frequency.setValueAtTime(50, ctx.currentTime + 0.4);
      gain.gain.setValueAtTime(0.3, ctx.currentTime);
      gain.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.8);
      osc.start();
      osc.stop(ctx.currentTime + 0.8);
    }
  };

  const fireConfetti = () => {
    const duration = 3 * 1000;
    const end = Date.now() + duration;

    const frame = () => {
      confetti({
        particleCount: 5,
        angle: 60,
        spread: 55,
        origin: { x: 0 },
        colors: ['#3b82f6', '#10b981', '#f59e0b']
      });
      confetti({
        particleCount: 5,
        angle: 120,
        spread: 55,
        origin: { x: 1 },
        colors: ['#3b82f6', '#10b981', '#f59e0b']
      });

      if (Date.now() < end) {
        requestAnimationFrame(frame);
      }
    };
    frame();
  };

  const startGame = () => {
    initAudio();
    setScore(0);
    setCurrentQuestionIdx(0);
    setLives(3);
    setTimeLeft(120);
    setIsGameOver(false);
    setIsAnswered(false);
    setSelectedAnswer(null);
    setGameState('PLAYING');
  };

  const handleAnswer = (answer: number | null) => {
    if (isAnswered) return;
    initAudio();
    setSelectedAnswer(answer);
    setIsAnswered(true);

    const isCorrect = answer === questions[currentQuestionIdx].correctAnswer;
    if (isCorrect) {
      setScore((prev) => prev + 1);
      playSound('correct');
      confetti({
        particleCount: 50,
        spread: 60,
        origin: { y: 0.8 },
        zIndex: 1000
      });
    } else {
      const newLives = lives - 1;
      setLives(newLives);
      if (newLives === 0) {
        playSound('gameover');
        setIsGameOver(true);
      } else {
        playSound('wrong');
      }
    }
  };

  const nextQuestion = () => {
    if (isGameOver) {
      finishGame();
      return;
    }
    
    if (currentQuestionIdx < questions.length - 1) {
      setCurrentQuestionIdx((prev) => prev + 1);
      setTimeLeft(120);
      setIsAnswered(false);
      setSelectedAnswer(null);
    } else {
      finishGame();
    }
  };

  const finishGame = async () => {
    setGameState('END');
    if (!isGameOver) {
      fireConfetti();
    }
    if (webhookUrl && studentName) {
      setIsSubmitting(true);
      try {
        await fetch(webhookUrl, {
          method: 'POST',
          mode: 'no-cors', // Ignore strict CORS since GS returns a redirect/different origin
          headers: {
            'Content-Type': 'text/plain', // Use plain to not trigger preflight CORS sometimes
          },
          body: JSON.stringify({
            name: studentName,
            kelas: studentClass,
            score: score,
            totalQuestions: questions.length
          })
        });
        setSubmitSuccess(true);
      } catch (err) {
        console.error("Gagal simpan data:", err);
        setSubmitSuccess(false);
      } finally {
        setIsSubmitting(false);
      }
    }
  };

  const saveSettings = () => {
    localStorage.setItem('OhmSheetsWebhookUrl', webhookUrl);
    setShowSettings(false);
  };

  return (
    <div className="min-h-screen flex flex-col bg-[#5C94FC] text-slate-100 font-bubbly selection:bg-yellow-300 selection:text-red-900 overflow-x-hidden relative cloud-bg">
      
      {/* Background Decorative Elements */}
      <div className="absolute top-20 right-10 opacity-80 pointer-events-none text-6xl">☁️</div>
      <div className="absolute top-40 left-10 opacity-70 pointer-events-none text-7xl">☁️</div>
      <div className="absolute bottom-20 right-20 opacity-90 pointer-events-none text-5xl">🍄</div>

      {/* Header */}
      <header className="flex justify-between items-center px-6 py-4 bg-[#E52521] border-b-4 border-black sticky top-0 z-50">
        <div className="flex items-center gap-3">
          <div className="bg-[#FBD000] p-2 rounded-lg mario-border mario-shadow shadow-[2px_2px_0_#000] flex items-center justify-center relative overflow-hidden">
            <span className="absolute top-0 left-0 w-full h-1 bg-white opacity-40"></span>
            <Zap className="text-black w-6 h-6 fill-current stroke-[1.5]" />
          </div>
          <div>
            <span className="text-white font-pixel text-[8px] sm:text-[10px] uppercase block mb-1 drop-shadow-[1px_1px_0_#000]">Tingkatan 2</span>
            <h1 className="font-bubbly font-black text-2xl sm:text-3xl text-white tracking-wide uppercase drop-shadow-[2px_2px_0_#000]" style={{ WebkitTextStroke: '1.5px black' }}>
              MISI HUKUM OHM
            </h1>
          </div>
        </div>
        <button 
          onClick={() => setShowSettings(true)}
          className="p-2 bg-blue-500 rounded-full mario-border hover:bg-blue-400 active:translate-y-1 transition-transform"
          title="Tetapan Cikgu"
        >
          <Settings className="w-5 h-5 text-white stroke-[2.5]" />
        </button>
      </header>

      {/* Main Content */}
      <main className="max-w-2xl mx-auto p-4 sm:p-6 md:p-8 min-h-[calc(100vh-100px)] flex flex-col justify-center relative z-10">
        <AnimatePresence mode="wait">
          
          {/* STATE: START */}
          {gameState === 'START' && !showSettings && (
            <motion.div 
              key="start"
              initial={{ opacity: 0, y: 30 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -30 }}
              className="bg-[#F8D7A6] text-black rounded-2xl p-6 sm:p-10 mario-border mario-shadow-lg relative"
            >
              <div className="absolute -top-4 -right-4 w-12 h-12 bg-yellow-400 rounded-full mario-border flex items-center justify-center rotate-12 z-20">
                <span className="animate-pulse text-2xl">⭐</span>
              </div>
              <div className="text-center mb-8 bg-white/70 p-4 rounded-xl mario-border">
                <h2 className="text-3xl sm:text-4xl font-black font-bubbly text-[#E52521] mb-2 leading-tight uppercase drop-shadow-[2px_2px_0_#000]" style={{ WebkitTextStroke: '1px black' }}>
                  Super RBT Bros!
                </h2>
                <p className="text-slate-800 font-bubbly text-lg font-semibold">
                  Uji kemahiran anda mengira Voltan ⚡, Arus 💡, dan Rintangan 🔌 untuk peralatan harian di Malaysia. Let's-a-go!
                </p>
              </div>

              <div className="space-y-5 max-w-sm mx-auto">
                <button
                  onClick={startGame}
                  className="w-full mt-2 bg-[#43B047] hover:bg-[#328a36] text-white font-bubbly text-2xl font-black py-4 rounded-xl flex justify-center items-center gap-3 mario-btn shadow-[0_6px_0_#000] active:shadow-[0_0px_0_#000] transition-all uppercase tracking-wide"
                >
                  <Gamepad2 className="w-8 h-8 stroke-[2.5]" />
                  START GAME
                </button>
              </div>
            </motion.div>
          )}

          {/* STATE: PLAYING */}
          {gameState === 'PLAYING' && !showSettings && (() => {
            const q = questions[currentQuestionIdx];
            return (
              <motion.div 
                key="playing"
                initial={{ opacity: 0, scale: 0.95 }}
                animate={{ opacity: 1, scale: 1 }}
                exit={{ opacity: 0, scale: 1.05 }}
                transition={{ duration: 0.3 }}
                className="w-full"
              >
                {/* Scoreboard / Progress */}
                <div className="mb-4 bg-[#F8D7A6] p-3 rounded-xl mario-border flex justify-between items-center shadow-[0_4px_0_#000]">
                  {/* Timer */}
                  <div className={`flex items-center gap-2 font-pixel text-lg ${timeLeft <= 10 ? 'text-red-600 animate-pulse' : 'text-slate-900'} drop-shadow-[1px_1px_0_#fff]`}>
                    <Clock className="w-6 h-6 stroke-[2.5]" />
                    <span>{Math.floor(timeLeft / 60).toString().padStart(2, '0')}:{(timeLeft % 60).toString().padStart(2, '0')}</span>
                  </div>

                  {/* Level Info */}
                  <div className="text-center">
                    <span className="block font-pixel text-[10px] text-slate-800 uppercase mb-1">Misi {q.type}</span>
                    <span className="font-bubbly text-xl font-black text-[#E52521] drop-shadow-[1px_1px_0_#000]" style={{ WebkitTextStroke: '0.5px black' }}>
                      LEVEL {currentQuestionIdx + 1}
                    </span>
                  </div>

                  {/* Lives */}
                  <div className="flex gap-1">
                    {[...Array(3)].map((_, i) => (
                      <Heart 
                        key={i} 
                        className={`w-6 h-6 sm:w-8 sm:h-8 ${i < lives ? 'text-[#E52521] fill-[#E52521] drop-shadow-[1px_1px_0_#000]' : 'text-slate-400 fill-slate-300'}`} 
                      />
                    ))}
                  </div>
                </div>

                {/* Progress bar */}
                <div className="mb-8 h-4 w-full bg-slate-200 mario-border rounded overflow-hidden p-0.5">
                  <motion.div 
                    className="h-full bg-gradient-to-b from-[#43B047] to-[#2b752e]"
                    initial={{ width: 0 }}
                    animate={{ width: `${((currentQuestionIdx) / questions.length) * 100}%` }}
                  />
                </div>

                {/* Question Card */}
                <div className="bg-[#FFFCE0] text-black rounded-2xl p-6 sm:p-10 mario-border mario-shadow-lg relative">
                  <div className="absolute top-[-25px] left-1/2 -translate-x-1/2 bg-[#049CD8] text-white px-4 py-2 mario-border rounded-xl font-pixel text-[10px] shadow-[0_4px_0_#000]">
                    SOALAN KUIZ
                  </div>
                  <h3 className="text-xl sm:text-2xl mt-4 leading-relaxed font-black font-bubbly text-slate-900 mb-8">
                    {q.text}
                  </h3>

                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-5">
                    {q.options.map((opt, idx) => {
                      const isSelected = selectedAnswer === opt;
                      const isCorrectAnswer = opt === q.correctAnswer;
                      
                      let btnClass = "bg-[#FBD000] hover:bg-[#ffe34d] text-slate-900 mario-btn";
                      
                      if (isAnswered) {
                        if (isCorrectAnswer) {
                          btnClass = "bg-[#43B047] text-white border-4 border-black shadow-[0_2px_0_#000] transform scale-[1.02] z-10 opacity-100";
                        } else if (isSelected && !isCorrectAnswer) {
                          btnClass = "bg-[#E52521] text-white border-4 border-black shadow-[0_2px_0_#000] opacity-80";
                        } else {
                          btnClass = "bg-[#FBD000] text-slate-700 mario-border opacity-40 shadow-none transform translate-y-[4px]";
                        }
                      }

                      return (
                        <button
                          key={idx}
                          onClick={() => handleAnswer(opt)}
                          disabled={isAnswered}
                          className={`p-4 rounded-xl font-bubbly outline-none text-xl sm:text-2xl font-black transition-all ${btnClass} flex items-center justify-between`}
                        >
                          <span style={{ WebkitTextStroke: isAnswered && isCorrectAnswer ? '0.5px black' : '0px' }}>{opt}{q.unit}</span>
                          {isAnswered && isCorrectAnswer && <div className="bg-white rounded-full p-1 border-2 border-black"><CheckCircle2 className="w-5 h-5 text-green-600 stroke-[3]" /></div>}
                          {isAnswered && isSelected && !isCorrectAnswer && <div className="bg-white rounded-full p-1 border-2 border-black"><XCircle className="w-5 h-5 text-red-600 stroke-[3]" /></div>}
                        </button>
                      );
                    })}
                  </div>

                  {/* Feedback Area */}
                  <AnimatePresence>
                    {isAnswered && (
                      <motion.div
                        initial={{ opacity: 0, height: 0, y: 10 }}
                        animate={{ opacity: 1, height: 'auto', y: 0 }}
                        className="mt-8 pt-6 border-t-[3px] border-dashed border-slate-300 font-bubbly overflow-hidden"
                      >
                        <div className={`p-5 rounded-xl flex gap-4 mario-border shadow-[4px_4px_0_#000] ${selectedAnswer === q.correctAnswer ? 'bg-white text-green-900' : 'bg-white text-red-900'}`}>
                          <div className="mt-1">
                            {selectedAnswer === q.correctAnswer ? (
                              <div className="w-10 h-10 bg-[#43B047] rounded-full mario-border flex items-center justify-center text-white text-xl">⭐</div>
                            ) : (
                              <div className="w-10 h-10 bg-[#E52521] rounded-full mario-border flex items-center justify-center text-white animate-bounce">🍄</div>
                            )}
                          </div>
                          <div className="flex-1">
                            <p className="font-pixel text-[12px] mb-2 leading-loose">
                              {selectedAnswer === q.correctAnswer ? '1-UP! TEPAT SEKALI!' : 'MAMA MIA! SALAH.'}
                            </p>
                            {selectedAnswer !== q.correctAnswer && (
                              <p className="font-bold mb-2 opacity-100 text-red-700 bg-red-100 inline-block px-2 py-1 rounded mario-border text-sm">
                                JAWAPAN BENAR: {q.correctAnswer}{q.unit}
                              </p>
                            )}
                            <p className="opacity-90 font-semibold">{q.explanation}</p>
                          </div>
                        </div>

                        <div className="mt-6 flex justify-end">
                          <button
                            onClick={nextQuestion}
                            className="bg-[#FBD000] hover:bg-[#ffe34d] text-black font-bubbly text-xl font-black py-3 px-8 rounded-xl flex items-center gap-2 mario-btn uppercase"
                          >
                            {currentQuestionIdx === questions.length - 1 ? 'LIHAT KEPUTUSAN' : 'SETERUSNYA'}
                            <ArrowRight className="w-6 h-6 stroke-[3]" />
                          </button>
                        </div>
                      </motion.div>
                    )}
                  </AnimatePresence>
                </div>
                
                {/* V-I-R Triangle helper (Optional info) */}
                <div className="mt-8 text-center text-[#9c4c23] text-sm font-bold flex items-center justify-center gap-2 font-bubbly uppercase tracking-wider bg-white/40 max-w-max mx-auto px-4 py-2 rounded-xl mario-border">
                  <BookOpen className="w-5 h-5" />
                  <span>Petunjuk: Segi Tiga Ohm (V = I × R)</span>
                </div>
              </motion.div>
            );
          })()}

          {/* STATE: END */}
          {gameState === 'END' && !showSettings && (
            <motion.div 
              key="end"
              initial={{ opacity: 0, scale: 0.9 }}
              animate={{ opacity: 1, scale: 1 }}
              className={`text-black rounded-3xl p-8 sm:p-12 mario-border mario-shadow-lg relative text-center ${isGameOver ? 'bg-[#ffc8c8]' : 'bg-[#FFFCE0]'}`}
            >
              <div className={`w-32 h-32 text-black rounded-full flex items-center justify-center mx-auto mb-6 border-4 border-black shadow-[inset_0_-8px_0_rgba(0,0,0,0.1)] ${isGameOver ? 'bg-[#E52521] text-white' : 'bg-[#FBD000]'}`}>
                {isGameOver ? <Skull className="w-16 h-16 stroke-[1.5]" /> : <Trophy className="w-16 h-16 stroke-[1.5]" />}
              </div>
              
              <h2 className="text-3xl sm:text-4xl font-bubbly font-black text-[#E52521] mb-2 uppercase drop-shadow-[2px_2px_0_#000]" style={{ WebkitTextStroke: '1px black' }}>
                {isGameOver ? 'GAME OVER!' : 'LEVEL CLEAR!'}
              </h2>
              <p className="text-slate-800 mb-8 font-bubbly font-bold text-2xl uppercase">
                {isGameOver ? 'CUBA LAGI!' : 'TAHNIAH, HEBAT!'}
              </p>

              <div className="bg-white rounded-2xl p-6 mario-border mb-8 max-w-sm mx-auto shadow-[inset_0_4px_10px_rgba(0,0,0,0.1)]">
                <p className="text-xs font-pixel uppercase text-slate-500 mb-4">SKOR AKHIR</p>
                <div className={`text-7xl font-black font-bubbly drop-shadow-[2px_2px_0_#000] ${isGameOver ? 'text-[#E52521]' : 'text-[#43B047]'}`} style={{ WebkitTextStroke: '2px black' }}>
                  {score}<span className="text-4xl text-slate-400 drop-shadow-none" style={{ WebkitTextStroke: '0px' }}>/{questions.length}</span>
                </div>
              </div>

              {webhookUrl && (
                <div className="mb-8 font-bubbly font-bold">
                  {isSubmitting ? (
                    <p className="text-slate-600 flex items-center justify-center gap-2">
                      <RefreshCcw className="w-4 h-4 animate-spin" /> SEDANG MEREKOD KE SHEETS...
                    </p>
                  ) : submitSuccess === true ? (
                    <p className="text-green-600 flex items-center justify-center gap-2 text-xl">
                      ⭐ REKOD DISIMPAN!
                    </p>
                  ) : submitSuccess === false ? (
                    <p className="text-red-600">
                      RALAT MEREKOD KE SHEETS.
                    </p>
                  ) : null}
                </div>
              )}

              <button
                onClick={() => setGameState('START')}
                className="bg-[#049CD8] hover:bg-[#0378a6] text-white font-bubbly font-black text-xl py-4 px-8 rounded-xl transition-all mx-auto flex items-center justify-center gap-2 mario-btn uppercase tracking-wide"
              >
                <RefreshCcw className="w-6 h-6 stroke-[2.5]" /> PLAY AGAIN
              </button>
            </motion.div>
          )}

          {/* TEACHER SETTINGS MODAL overlay */}
          {showSettings && (
            <motion.div 
              key="settings"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: 10 }}
              className="bg-[#FFFCE0] text-black rounded-3xl p-6 sm:p-10 mario-shadow-lg mario-border relative max-w-xl mx-auto w-full z-50 font-bubbly"
            >
              <button 
                onClick={() => setShowSettings(false)}
                className="absolute -top-4 -right-4 bg-[#E52521] text-white p-2 rounded-full mario-border hover:scale-110 transition-transform shadow-[0_4px_0_#000]"
              >
                <XCircle className="w-8 h-8" />
              </button>
              
              <h2 className="text-2xl sm:text-3xl font-black text-[#E52521] mb-6 flex items-center gap-3 uppercase drop-shadow-[1px_1px_0_#000]" style={{ WebkitTextStroke: '1px black' }}>
                <Settings className="w-8 h-8 text-black stroke-[2] drop-shadow-none" /> TETAPAN PIPA
              </h2>
              
              <div className="space-y-6">
                <div>
                  <label className="block text-sm font-bold text-slate-900 mb-2 uppercase">Google Apps Script Webhook URL</label>
                  <p className="text-sm border-l-4 border-[#049CD8] pl-3 text-slate-700 bg-white/50 py-2 mb-3 font-medium">
                    Masukkan Web App URL anda di sini. Semua rekod keputusan akan dihantar ke paip ini secara automatik.
                  </p>
                  <input 
                    type="url" 
                    placeholder="https://script.google.com/macros/s/.../exec"
                    className="w-full px-4 py-3 rounded-lg mario-border focus:bg-white bg-slate-50 focus:ring-4 focus:ring-blue-400 outline-none transition-colors text-sm"
                    value={webhookUrl}
                    onChange={(e) => setWebhookUrl(e.target.value)}
                  />
                </div>

                <div className="bg-white mario-border rounded-xl p-4">
                  <h4 className="text-sm font-bold text-slate-900 justify-between flex items-center mb-2 uppercase border-b-2 border-slate-200 pb-2">
                    Kod Apps Script 
                    <span className="text-[10px] font-pixel text-slate-600 bg-slate-200 px-2 py-1 rounded">RUJUKAN</span>
                  </h4>
                  <pre className="text-[10px] sm:text-xs text-slate-700 overflow-x-auto bg-[#F8D7A6] p-3 rounded-lg mario-border font-mono">
                    {APPS_SCRIPT_CODE}
                  </pre>
                </div>

                <button
                  onClick={saveSettings}
                  className="w-full bg-[#43B047] hover:bg-[#328a36] text-white font-bubbly font-black text-xl py-4 rounded-xl flex items-center justify-center gap-2 mario-btn uppercase"
                >
                  <Save className="w-6 h-6 stroke-[2.5]" /> SIMPAN
                </button>
              </div>
            </motion.div>
          )}

        </AnimatePresence>
      </main>

      {/* Footer Label */}
      <footer className="mt-auto p-4 flex flex-col sm:flex-row justify-between items-center z-10 bg-[#E52521] border-t-4 border-black text-white font-pixel text-[8px] sm:text-[10px]">
        <p className="mb-2 sm:mb-0 drop-shadow-[1px_1px_0_#000]">🍄 RBT: AKTIVITI INDUKSI</p>
        <p className="drop-shadow-[1px_1px_0_#000]">KSSM TINGKATAN 2 ⭐</p>
      </footer>
    </div>
  );
}
