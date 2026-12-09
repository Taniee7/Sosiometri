import React, { useEffect, useMemo, useRef, useState } from 'react';
import { initializeApp } from 'firebase/app';
import {
  getAuth,
  signInWithEmailAndPassword,
  createUserWithEmailAndPassword,
  signInAnonymously,
  signOut,
  onAuthStateChanged,
} from 'firebase/auth';
import {
  getFirestore,
  collection,
  doc,
  setDoc,
  addDoc,
  updateDoc,
  deleteDoc,
  onSnapshot,
  query,
  where,
  getDocs,
  writeBatch,
} from 'firebase/firestore';
import * as XLSX from 'xlsx';
import {
  Users,
  UserCheck,
  UserX,
  ClipboardList,
  Activity,
  Plus,
  Search,
  Download,
  Printer,
  Share2,
  Copy,
  Check,
  Trash2,
  Edit3,
  Eye,
  Lock,
  Unlock,
  LogOut,
  ArrowLeft,
  Sparkles,
  BookOpen,
  HeartHandshake,
  ShieldCheck,
  Network,
  BarChart3,
  History,
  ZoomIn,
  ZoomOut,
  RotateCcw,
  CheckCircle2,
  AlertCircle,
  Send,
  GraduationCap,
  KeyRound,
  Calendar,
  FileSpreadsheet,
  FileText,
  Info,
} from 'lucide-react';

// ============================================================================
// KONFIGURASI FIREBASE
// Ganti nilai firebaseConfig di bawah ini dengan konfigurasi proyek Firebase Anda
// dari Firebase Console -> Project Settings -> Your apps (Web).
// ============================================================================
const firebaseConfig = {
  apiKey: "AIzaSyCeQ-AjzIGMmJd-f4LRwB2j4t11h5vv-BU",
  authDomain: "sosiometri-f407f.firebaseapp.com",
  projectId: "sosiometri-f407f",
  storageBucket: "sosiometri-f407f.firebasestorage.app",
  messagingSenderId: "600157599769",
  appId: "1:600157599769:web:24b720d34d2acaf8179288",
};

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

// ============================================================================
// BANK SOAL SOSIOMETRI BAWAAN (4 ASPEK)
// ============================================================================
const BANK_SOAL_SOSIOMETRI = [
  {
    id: 'q-pertemanan-1',
    aspect: 'Pertemanan',
    text: 'Siapa teman yang paling kamu sukai untuk diajak menghabiskan waktu bersama di sekolah?',
    maxChoices: 3,
    required: true,
  },
  {
    id: 'q-pertemanan-2',
    aspect: 'Pertemanan',
    text: 'Siapa teman yang paling kamu pilih untuk menjadi teman dekat?',
    maxChoices: 3,
    required: true,
  },
  {
    id: 'q-belajar-1',
    aspect: 'Belajar',
    text: 'Siapa teman yang paling kamu pilih untuk diajak belajar bersama?',
    maxChoices: 3,
    required: true,
  },
  {
    id: 'q-belajar-2',
    aspect: 'Belajar',
    text: 'Siapa teman yang paling kamu pilih untuk menjadi rekan dalam mengerjakan tugas kelompok?',
    maxChoices: 3,
    required: true,
  },
  {
    id: 'q-kepercayaan-1',
    aspect: 'Kepercayaan',
    text: 'Siapa teman yang paling kamu percaya untuk berbagi cerita?',
    maxChoices: 2,
    required: true,
  },
  {
    id: 'q-kepercayaan-2',
    aspect: 'Kepercayaan',
    text: 'Siapa teman yang paling kamu pilih ketika membutuhkan bantuan?',
    maxChoices: 2,
    required: true,
  },
  {
    id: 'q-kerjasama-1',
    aspect: 'Kerja Sama',
    text: 'Siapa teman yang paling kamu pilih untuk bekerja sama dalam suatu kegiatan?',
    maxChoices: 3,
    required: true,
  },
  {
    id: 'q-kerjasama-2',
    aspect: 'Kerja Sama',
    text: 'Siapa teman yang paling kamu pilih untuk menjadi anggota kelompok?',
    maxChoices: 3,
    required: true,
  },
];

// ============================================================================
// FUNGSI BANTUAN
// ============================================================================
function generateAccessCode(className = 'KLS', index = 1) {
  const cleanClass = (className || 'KLS').replace(/[^A-Za-z0-9]/g, '').toUpperCase().slice(0, 5) || 'KLS';
  const rand = Math.floor(1000 + Math.random() * 9000);
  return `BK-${cleanClass}-${rand}${index > 99 ? '' : ''}`;
}

function generateAssessmentCode(title = 'ASM') {
  const clean = (title || 'ASM').replace(/[^A-Za-z0-9]/g, '').toUpperCase().slice(0, 4) || 'ASM';
  const rand = Math.floor(100 + Math.random() * 900);
  return `SOS-${clean}-${rand}`;
}

function formatDateInput(offsetDays = 0) {
  const d = new Date(Date.now() + offsetDays * 86400000);
  return d.toISOString().split('T')[0];
}

// ============================================================================
// KOMPONEN VISUALISASI SOSIOGRAM INTERAKTIF (SVG NETWORK GRAPH)
// ============================================================================
function SosiogramGraph({ students, responses, selectedQuestionId }) {
  const [zoom, setZoom] = useState(1);
  const [pan, setPan] = useState({ x: 0, y: 0 });
  const [dragging, setDragging] = useState(false);
  const [dragStart, setDragStart] = useState({ x: 0, y: 0 });
  const [hoveredId, setHoveredId] = useState(null);

  const width = 760;
  const height = 460;
  const centerX = width / 2;
  const centerY = height / 2;
  const radius = Math.min(width, height) * 0.34;

  const nodes = useMemo(() => {
    const total = students.length || 1;
    return students.map((st, idx) => {
      const angle = (2 * Math.PI * idx) / total - Math.PI / 2;
      return {
        ...st,
        x: centerX + radius * Math.cos(angle),
        y: centerY + radius * Math.sin(angle),
      };
    });
  }, [students, centerX, centerY, radius]);

  const nodeMap = useMemo(() => {
    const map = {};
    nodes.forEach((n) => {
      map[n.id] = n;
    });
    return map;
  }, [nodes]);

  const edges = useMemo(() => {
    const rawPairs = [];
    responses.forEach((resp) => {
      const choicesByQ = resp.choicesByQuestion || {};
      const questionIds =
        selectedQuestionId === 'ALL' ? Object.keys(choicesByQ) : [selectedQuestionId];

      questionIds.forEach((qId) => {
        const targets = choicesByQ[qId] || [];
        targets.forEach((targetId) => {
          if (targetId && targetId !== resp.studentId && nodeMap[resp.studentId] && nodeMap[targetId]) {
            rawPairs.push({ from: resp.studentId, to: targetId, questionId: qId });
          }
        });
      });
    });

    const pairCount = {};
    rawPairs.forEach((p) => {
      const key = `${p.from}->${p.to}`;
      pairCount[key] = (pairCount[key] || 0) + 1;
    });

    const uniqueKeys = Object.keys(pairCount);
    return uniqueKeys.map((key) => {
      const [from, to] = key.split('->');
      const reverseKey = `${to}->${from}`;
      const isMutual = Boolean(pairCount[reverseKey]);
      return {
        id: key,
        from,
        to,
        weight: pairCount[key],
        isMutual,
      };
    });
  }, [responses, selectedQuestionId, nodeMap]);

  const counts = useMemo(() => {
    const received = {};
    const given = {};
    students.forEach((s) => {
      received[s.id] = 0;
      given[s.id] = 0;
    });
    responses.forEach((resp) => {
      const choicesByQ = resp.choicesByQuestion || {};
      const questionIds =
        selectedQuestionId === 'ALL' ? Object.keys(choicesByQ) : [selectedQuestionId];
      questionIds.forEach((qId) => {
        const targets = choicesByQ[qId] || [];
        given[resp.studentId] = (given[resp.studentId] || 0) + targets.length;
        targets.forEach((tId) => {
          if (received[tId] !== undefined) {
            received[tId] += 1;
          }
        });
      });
    });
    return { received, given };
  }, [students, responses, selectedQuestionId]);

  const handleMouseDown = (e) => {
    setDragging(true);
    setDragStart({ x: e.clientX - pan.x, y: e.clientY - pan.y });
  };

  const handleMouseMove = (e) => {
    if (!dragging) return;
    setPan({ x: e.clientX - dragStart.x, y: e.clientY - dragStart.y });
  };

  const handleMouseUp = () => {
    setDragging(false);
  };

  if (students.length === 0) {
    return (
      <div className="h-80 flex items-center justify-center bg-sky-50/50 rounded-2xl border border-dashed border-sky-200 text-slate-500 text-sm">
        Belum ada data siswa untuk divisualisasikan pada sosiogram.
      </div>
    );
  }

  return (
    <div className="space-y-3">
      <div className="flex flex-wrap items-center justify-between gap-3 bg-sky-50/70 p-3 rounded-xl border border-sky-100">
        <div className="flex flex-wrap items-center gap-4 text-xs text-slate-700">
          <span className="flex items-center gap-1.5">
            <span className="inline-block w-5 h-0.5 bg-emerald-500 rounded" />
            <strong>Timbal Balik (Mutual)</strong>
          </span>
          <span className="flex items-center gap-1.5">
            <span className="inline-block w-5 h-0.5 bg-sky-500 border-b border-dashed" />
            <span>Satu Arah</span>
          </span>
          <span className="flex items-center gap-1.5">
            <span className="inline-block w-3 h-3 rounded-full bg-amber-100 border-2 border-amber-400" />
            <span>0 Pilihan Diterima</span>
          </span>
          <span className="flex items-center gap-1.5">
            <span className="inline-block w-3 h-3 rounded-full bg-sky-100 border-2 border-sky-500" />
            <span>Memiliki Pilihan</span>
          </span>
        </div>

        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={() => setZoom((z) => Math.min(2, +(z + 0.15).toFixed(2)))}
            className="p-1.5 rounded-lg bg-white border border-sky-200 text-sky-700 hover:bg-sky-50"
            title="Perbesar"
          >
            <ZoomIn className="w-4 h-4" />
          </button>
          <span className="text-xs font-medium text-slate-600 w-12 text-center">
            {Math.round(zoom * 100)}%
          </span>
          <button
            type="button"
            onClick={() => setZoom((z) => Math.max(0.6, +(z - 0.15).toFixed(2)))}
            className="p-1.5 rounded-lg bg-white border border-sky-200 text-sky-700 hover:bg-sky-50"
            title="Perkecil"
          >
            <ZoomOut className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => {
              setZoom(1);
              setPan({ x: 0, y: 0 });
            }}
            className="p-1.5 rounded-lg bg-white border border-sky-200 text-sky-700 hover:bg-sky-50"
            title="Reset Posisi"
          >
            <RotateCcw className="w-4 h-4" />
          </button>
        </div>
      </div>

      <div
        onMouseDown={handleMouseDown}
        onMouseMove={handleMouseMove}
        onMouseUp={handleMouseUp}
        onMouseLeave={handleMouseUp}
        className="relative w-full overflow-hidden rounded-2xl border border-sky-200 bg-gradient-to-br from-white via-sky-50/40 to-indigo-50/40 cursor-grab active:cursor-grabbing select-none"
        style={{ height: '460px' }}
      >
        <svg viewBox={`0 0 ${width} ${height}`} className="w-full h-full">
          <defs>
            <marker
              id="arrow-sky"
              viewBox="0 0 10 10"
              refX="24"
              refY="5"
              markerWidth="6"
              markerHeight="6"
              orient="auto-start-reverse"
            >
              <path d="M 0 1.5 L 10 5 L 0 8.5 z" fill="#0284c7" />
            </marker>
            <marker
              id="arrow-mutual"
              viewBox="0 0 10 10"
              refX="24"
              refY="5"
              markerWidth="6.5"
              markerHeight="6.5"
              orient="auto-start-reverse"
            >
              <path d="M 0 1.5 L 10 5 L 0 8.5 z" fill="#10b981" />
            </marker>
          </defs>

          <g
            transform={`translate(${pan.x}, ${pan.y}) scale(${zoom})`}
            style={{ transformOrigin: `${centerX}px ${centerY}px` }}
          >
            {edges.map((edge) => {
              const source = nodeMap[edge.from];
              const target = nodeMap[edge.to];
              if (!source || !target) return null;

              const isHighlighted =
                hoveredId && (hoveredId === edge.from || hoveredId === edge.to);

              const midX = (source.x + target.x) / 2;
              const midY = (source.y + target.y) / 2;
              const dx = target.x - source.x;
              const dy = target.y - source.y;
              const curveOffset = edge.isMutual ? 18 : 8;
              const ctrlX = midX - dy * (curveOffset / (Math.hypot(dx, dy) || 1));
              const ctrlY = midY + dx * (curveOffset / (Math.hypot(dx, dy) || 1));

              const strokeColor = edge.isMutual ? '#10b981' : '#0284c7';
              const markerEnd = edge.isMutual ? 'url(#arrow-mutual)' : 'url(#arrow-sky)';

              return (
                <path
                  key={edge.id}
                  d={`M ${source.x} ${source.y} Q ${ctrlX} ${ctrlY} ${target.x} ${target.y}`}
                  fill="none"
                  stroke={strokeColor}
                  strokeWidth={isHighlighted ? 2.8 : edge.isMutual ? 2.2 : 1.5}
                  strokeDasharray={edge.isMutual ? undefined : '4 3'}
                  strokeOpacity={hoveredId ? (isHighlighted ? 0.95 : 0.18) : 0.72}
                  markerEnd={markerEnd}
                />
              );
            })}

            {nodes.map((node) => {
              const recCount = counts.received[node.id] || 0;
              const isZero = recCount === 0;
              const isHovered = hoveredId === node.id;

              const fillColor = isZero ? '#fef3c7' : '#e0f2fe';
              const strokeColor = isZero ? '#f59e0b' : '#0284c7';

              return (
                <g
                  key={node.id}
                  transform={`translate(${node.x}, ${node.y})`}
                  onMouseEnter={() => setHoveredId(node.id)}
                  onMouseLeave={() => setHoveredId(null)}
                  className="cursor-pointer"
                  opacity={hoveredId && !isHovered ? 0.55 : 1}
                >
                  <circle
                    r={isHovered ? 24 : 21}
                    fill={fillColor}
                    stroke={strokeColor}
                    strokeWidth={isHovered ? 3 : 2}
                  />
                  <text
                    textAnchor="middle"
                    dy="4"
                    className="text-[11px] font-bold fill-slate-800 pointer-events-none"
                  >
                    {recCount}
                  </text>
                  <text
                    textAnchor="middle"
                    dy="35"
                    className="text-[11px] font-semibold fill-slate-800 pointer-events-none"
                  >
                    {node.name.split(' ').slice(0, 2).join(' ')}
                  </text>
                </g>
              );
            })}
          </g>
        </svg>

        <div className="absolute bottom-2.5 left-3 text-[11px] text-slate-500 bg-white/90 px-2.5 py-1 rounded-lg border border-sky-100">
          Seret area untuk menggeser • Arahkan kursor ke nama siswa untuk menyorot pilihan • Angka di lingkaran = jumlah pilihan diterima
        </div>
      </div>
    </div>
  );
}

// ============================================================================
// APLIKASI UTAMA SOSIOMETRI BK
// ============================================================================
export default function App() {
  const [authUser, setAuthUser] = useState(null);
  const [authReady, setAuthReady] = useState(false);
  const [view, setView] = useState('landing');
  const [teacherTab, setTeacherTab] = useState('dashboard');

  const [activeStudent, setActiveStudent] = useState(null);
  const [studentAccessInput, setStudentAccessInput] = useState('');
  const [studentLoginError, setStudentLoginError] = useState('');
  const [studentLoginLoading, setStudentLoginLoading] = useState(false);

  const [teacherEmail, setTeacherEmail] = useState('');
  const [teacherPassword, setTeacherPassword] = useState('');
  const [isRegisterMode, setIsRegisterMode] = useState(false);
  const [teacherAuthError, setTeacherAuthError] = useState('');
  const [teacherAuthLoading, setTeacherAuthLoading] = useState(false);

  const [classes, setClasses] = useState([]);
  const [students, setStudents] = useState([]);
  const [assessments, setAssessments] = useState([]);
  const [responses, setResponses] = useState([]);
  const [bannerNotice, setBannerNotice] = useState(null);
  const [seedingDemo, setSeedingDemo] = useState(false);

  const [newClassName, setNewClassName] = useState('');
  const [selectedClassFilter, setSelectedClassFilter] = useState('ALL');
  const [studentSearch, setStudentSearch] = useState('');
  const [studentForm, setStudentForm] = useState({
    id: null,
    name: '',
    nis: '',
    classId: '',
    accessCode: '',
  });
  const [copiedCodeId, setCopiedCodeId] = useState(null);

  const [assessmentForm, setAssessmentForm] = useState({
    id: null,
    title: '',
    classId: '',
    description: '',
    instructions:
      'Pilihlah teman sekelas yang sesuai dengan setiap pernyataan di bawah ini secara jujur dan objektif. Jawaban Anda bersifat rahasia dan hanya digunakan untuk layanan Bimbingan dan Konseling.',
    maxChoicesPerQuestion: 3,
    startDate: formatDateInput(0),
    endDate: formatDateInput(7),
    status: 'aktif',
    questions: [
      { ...BANK_SOAL_SOSIOMETRI[0] },
      { ...BANK_SOAL_SOSIOMETRI[2] },
      { ...BANK_SOAL_SOSIOMETRI[4] },
      { ...BANK_SOAL_SOSIOMETRI[6] },
    ],
  });
  const [customQuestionText, setCustomQuestionText] = useState('');
  const [customQuestionAspect, setCustomQuestionAspect] = useState('Pertemanan');
  const [customQuestionMax, setCustomQuestionMax] = useState(3);
  const [customQuestionRequired, setCustomQuestionRequired] = useState(true);
  const [copiedShareId, setCopiedShareId] = useState(null);

  const [selectedResultAssessmentId, setSelectedResultAssessmentId] = useState('');
  const [selectedQuestionFilter, setSelectedQuestionFilter] = useState('ALL');
  const [resultStudentSearch, setResultStudentSearch] = useState('');

  const [takingAssessment, setTakingAssessment] = useState(null);
  const [studentAnswers, setStudentAnswers] = useState({});
  const [reviewBeforeSubmit, setReviewBeforeSubmit] = useState(false);
  const [submittingAnswer, setSubmittingAnswer] = useState(false);
  const [submittedSuccessMessage, setSubmittedSuccessMessage] = useState('');

  const reportPrintRef = useRef(null);

  useEffect(() => {
    const unsubAuth = onAuthStateChanged(auth, async (user) => {
      if (user) {
        setAuthUser(user);
        setAuthReady(true);
      } else {
        try {
          const cred = await signInAnonymously(auth);
          setAuthUser(cred.user);
        } catch (err) {
          console.error('Auth error:', err);
        } finally {
          setAuthReady(true);
        }
      }
    });
    return () => unsubAuth();
  }, []);

  useEffect(() => {
    if (!authReady || !authUser) return;

    const unsubClasses = onSnapshot(collection(db, 'classes'), (snap) => {
      const list = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
      list.sort((a, b) => (a.name || '').localeCompare(b.name || ''));
      setClasses(list);
    });

    const unsubStudents = onSnapshot(collection(db, 'students'), (snap) => {
      const list = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
      list.sort((a, b) => (a.name || '').localeCompare(b.name || ''));
      setStudents(list);
    });

    const unsubAssessments = onSnapshot(collection(db, 'assessments'), (snap) => {
      const list = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
      list.sort((a, b) => (b.createdAt || '').localeCompare(a.createdAt || ''));
      setAssessments(list);
    });

    const unsubResponses = onSnapshot(collection(db, 'responses'), (snap) => {
      const list = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
      setResponses(list);
    });

    return () => {
      unsubClasses();
      unsubStudents();
      unsubAssessments();
      unsubResponses();
    };
  }, [authReady, authUser]);

  useEffect(() => {
    if (assessments.length > 0 && !selectedResultAssessmentId) {
      setSelectedResultAssessmentId(assessments[0].id);
    }
  }, [assessments, selectedResultAssessmentId]);

  useEffect(() => {
    if (classes.length > 0) {
      setStudentForm((prev) => ({
        ...prev,
        classId: prev.classId || classes[0].id,
      }));
      setAssessmentForm((prev) => ({
        ...prev,
        classId: prev.classId || classes[0].id,
      }));
    }
  }, [classes]);

  useEffect(() => {
    const params = new URLSearchParams(window.location.search);
    const codeParam = params.get('code');
    if (codeParam) {
      setStudentAccessInput(codeParam.toUpperCase());
      setView('student-login');
    }
  }, []);

  const showToast = (type, message) => {
    setBannerNotice({ type, message });
    setTimeout(() => {
      setBannerNotice((prev) => (prev && prev.message === message ? null : prev));
    }, 4500);
  };

  const handleSeedDemoData = async () => {
    if (seedingDemo) return;
    setSeedingDemo(true);
    try {
      try {
        await createUserWithEmailAndPassword(auth, 'gurubk@sekolah.sch.id', '123456');
        await signInAnonymously(auth);
      } catch (_) {
        // Akun mungkin sudah ada
      }

      const classAId = 'kelas-xi-a';
      const classBId = 'kelas-x-b';

      await setDoc(doc(db, 'classes', classAId), {
        name: 'XI A',
        createdAt: new Date().toISOString(),
      });
      await setDoc(doc(db, 'classes', classBId), {
        name: 'X B',
        createdAt: new Date().toISOString(),
      });

      const demoStudents = [
        { id: 'stu-1001', name: 'Miftahul Hidayah', nis: '251001', classId: classAId, accessCode: 'BK-XIA-1001' },
        { id: 'stu-1002', name: 'Jessica Natalie', nis: '251002', classId: classAId, accessCode: 'BK-XIA-1002' },
        { id: 'stu-1003', name: 'Aina Jannati', nis: '251003', classId: classAId, accessCode: 'BK-XIA-1003' },
        { id: 'stu-1004', name: 'Azifatus Zahra', nis: '251004', classId: classAId, accessCode: 'BK-XIA-1004' },
        { id: 'stu-1005', name: 'Raka Pratama', nis: '251005', classId: classAId, accessCode: 'BK-XIA-1005' },
        { id: 'stu-1006', name: 'Nadia Kusuma', nis: '251006', classId: classAId, accessCode: 'BK-XIA-1006' },
        { id: 'stu-2001', name: 'Bima Sakti', nis: '252001', classId: classBId, accessCode: 'BK-XB-2001' },
        { id: 'stu-2002', name: 'Salsa Kirana', nis: '252002', classId: classBId, accessCode: 'BK-XB-2002' },
      ];

      for (const st of demoStudents) {
        await setDoc(doc(db, 'students', st.id), {
          name: st.name,
          nis: st.nis,
          classId: st.classId,
          accessCode: st.accessCode,
          createdAt: new Date().toISOString(),
        });
      }

      const asmId = 'asm-xi-a-semester1';
      const selectedQs = [
        BANK_SOAL_SOSIOMETRI[0],
        BANK_SOAL_SOSIOMETRI[2],
        BANK_SOAL_SOSIOMETRI[4],
        BANK_SOAL_SOSIOMETRI[6],
      ];

      await setDoc(doc(db, 'assessments', asmId), {
        title: 'Pemetaan Dinamika Pertemanan & Kelompok Belajar XI A',
        classId: classAId,
        code: 'SOS-XIA-101',
        description:
          'Asesmen sosiometri untuk memahami pola hubungan sosial, kerja sama kelompok, dan dukungan teman sebaya di kelas XI A.',
        instructions:
          'Pilih teman sekelas yang sesuai pada setiap pertanyaan (maksimal sesuai batas tiap soal). Anda tidak dapat memilih diri sendiri.',
        maxChoicesPerQuestion: 3,
        startDate: formatDateInput(-2),
        endDate: formatDateInput(14),
        status: 'aktif',
        questions: selectedQs,
        createdAt: new Date().toISOString(),
      });

      const sampleResponses = [
        {
          id: 'resp-stu-1002',
          assessmentId: asmId,
          studentId: 'stu-1002',
          classId: classAId,
          choicesByQuestion: {
            'q-pertemanan-1': ['stu-1003', 'stu-1004'],
            'q-belajar-1': ['stu-1003', 'stu-1005'],
            'q-kepercayaan-1': ['stu-1003'],
            'q-kerjasama-1': ['stu-1003', 'stu-1004'],
          },
          submittedAt: new Date().toISOString(),
        },
        {
          id: 'resp-stu-1003',
          assessmentId: asmId,
          studentId: 'stu-1003',
          classId: classAId,
          choicesByQuestion: {
            'q-pertemanan-1': ['stu-1002', 'stu-1004'],
            'q-belajar-1': ['stu-1002', 'stu-1006'],
            'q-kepercayaan-1': ['stu-1002'],
            'q-kerjasama-1': ['stu-1002', 'stu-1005'],
          },
          submittedAt: new Date().toISOString(),
        },
        {
          id: 'resp-stu-1004',
          assessmentId: asmId,
          studentId: 'stu-1004',
          classId: classAId,
          choicesByQuestion: {
            'q-pertemanan-1': ['stu-1002', 'stu-1003'],
            'q-belajar-1': ['stu-1003', 'stu-1005'],
            'q-kepercayaan-1': ['stu-1003'],
            'q-kerjasama-1': ['stu-1002', 'stu-1003'],
          },
          submittedAt: new Date().toISOString(),
        },
        {
          id: 'resp-stu-1005',
          assessmentId: asmId,
          studentId: 'stu-1005',
          classId: classAId,
          choicesByQuestion: {
            'q-pertemanan-1': ['stu-1003', 'stu-1006'],
            'q-belajar-1': ['stu-1002', 'stu-1003'],
            'q-kepercayaan-1': ['stu-1002'],
            'q-kerjasama-1': ['stu-1003', 'stu-1006'],
          },
          submittedAt: new Date().toISOString(),
        },
      ];

      for (const r of sampleResponses) {
        await setDoc(doc(db, 'responses', r.id), r);
      }

      setSelectedResultAssessmentId(asmId);
      showToast(
        'success',
        'Data simulasi sekolah tersimpan di database! Kode siswa belum mengisi: BK-XIA-1001 (Miftahul Hidayah).'
      );
    } catch (err) {
      console.error(err);
      showToast('error', 'Gagal mengisi data simulasi. Periksa aturan Firestore/Auth Anda.');
    } finally {
      setSeedingDemo(false);
    }
  };

  const handleTeacherAuthSubmit = async (e) => {
    e.preventDefault();
    setTeacherAuthError('');
    setTeacherAuthLoading(true);
    try {
      if (isRegisterMode) {
        await createUserWithEmailAndPassword(auth, teacherEmail.trim(), teacherPassword);
      } else {
        await signInWithEmailAndPassword(auth, teacherEmail.trim(), teacherPassword);
      }
      setView('teacher-app');
      setTeacherTab('dashboard');
      showToast('success', 'Berhasil masuk ke Dashboard Guru BK.');
    } catch (err) {
      console.error(err);
      setTeacherAuthError(
        isRegisterMode
          ? 'Pendaftaran gagal. Pastikan email valid dan kata sandi minimal 6 karakter.'
          : 'Email atau kata sandi tidak sesuai. (Tips: klik "Isi Data Simulasi Sekolah" lalu gunakan gurubk@sekolah.sch.id / 123456).'
      );
    } finally {
      setTeacherAuthLoading(false);
    }
  };

  const handleTeacherLogout = async () => {
    try {
      await signOut(auth);
      await signInAnonymously(auth);
      setView('landing');
      showToast('info', 'Anda telah keluar dari akun Guru BK.');
    } catch (err) {
      console.error(err);
    }
  };

  const handleStudentAccessLogin = async (e) => {
    e.preventDefault();
    setStudentLoginError('');
    const normalizedCode = studentAccessInput.trim().toUpperCase();
    if (!normalizedCode) {
      setStudentLoginError('Silakan masukkan kode akses pribadi Anda.');
      return;
    }

    setStudentLoginLoading(true);
    try {
      if (!auth.currentUser) {
        await signInAnonymously(auth);
      }
      const qRef = query(collection(db, 'students'), where('accessCode', '==', normalizedCode));
      const snap = await getDocs(qRef);
      if (snap.empty) {
        setStudentLoginError(
          'Kode akses tidak ditemukan di database. Periksa kembali kode dari Guru BK Anda.'
        );
      } else {
        const docSnap = snap.docs[0];
        const foundStudent = { id: docSnap.id, ...docSnap.data() };
        setActiveStudent(foundStudent);
        setTakingAssessment(null);
        setSubmittedSuccessMessage('');
        setView('student-app');
      }
    } catch (err) {
      console.error(err);
      setStudentLoginError('Terjadi kendala saat memverifikasi kode akses ke database.');
    } finally {
      setStudentLoginLoading(false);
    }
  };

  const handleStudentLogout = () => {
    setActiveStudent(null);
    setTakingAssessment(null);
    setStudentAnswers({});
    setReviewBeforeSubmit(false);
    setStudentAccessInput('');
    setView('landing');
  };

  const handleAddClass = async (e) => {
    e.preventDefault();
    const trimmed = newClassName.trim();
    if (!trimmed) return;
    try {
      await addDoc(collection(db, 'classes'), {
        name: trimmed,
        createdAt: new Date().toISOString(),
      });
      setNewClassName('');
      showToast('success', `Kelas "${trimmed}" berhasil ditambahkan.`);
    } catch (err) {
      showToast('error', 'Gagal menambah kelas.');
    }
  };
  const handleDeleteClass = async (classId, className) => {
    const confirmed = window.confirm(
      `Hapus kelas "${className}"? Pastikan data siswa/angket di kelas ini sudah dicek terlebih dahulu.`
    );
    if (!confirmed) return;

    try {
      await deleteDoc(doc(db, 'classes', classId));
      showToast('success', `Kelas "${className}" berhasil dihapus.`);
    } catch (err) {
      console.error(err);
      showToast('error', 'Gagal menghapus kelas.');
    }
  };

  const handleSaveStudent = async (e) => {
    e.preventDefault();
    if (!studentForm.name.trim() || !studentForm.classId) {
      showToast('error', 'Nama lengkap dan kelas siswa wajib diisi.');
      return;
    }
    const cls = classes.find((c) => c.id === studentForm.classId);
    const codeToSave =
      (studentForm.accessCode || '').trim().toUpperCase() ||
      generateAccessCode(cls?.name, students.length + 1);

    try {
      if (studentForm.id) {
        await updateDoc(doc(db, 'students', studentForm.id), {
          name: studentForm.name.trim(),
          nis: studentForm.nis.trim(),
          classId: studentForm.classId,
          accessCode: codeToSave,
        });
        showToast('success', `Data siswa "${studentForm.name.trim()}" diperbarui.`);
      } else {
        await addDoc(collection(db, 'students'), {
          name: studentForm.name.trim(),
          nis: studentForm.nis.trim(),
          classId: studentForm.classId,
          accessCode: codeToSave,
          createdAt: new Date().toISOString(),
        });
        showToast('success', `Siswa "${studentForm.name.trim()}" ditambahkan dengan kode ${codeToSave}.`);
      }
      setStudentForm({
        id: null,
        name: '',
        nis: '',
        classId: studentForm.classId,
        accessCode: '',
      });
    } catch (err) {
      showToast('error', 'Gagal menyimpan data siswa.');
    }
  };

  const handleDeleteStudent = async (student) => {
    if (!window.confirm(`Hapus data siswa "${student.name}"?`)) return;
    try {
      await deleteDoc(doc(db, 'students', student.id));
      showToast('info', `Data siswa "${student.name}" dihapus.`);
    } catch (err) {
      showToast('error', 'Gagal menghapus siswa.');
    }
  };

  const handleExcelImport = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data);
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const rows = XLSX.utils.sheet_to_json(worksheet);

      if (!rows.length) {
        showToast('error', 'File Excel kosong atau format kolom tidak terbaca.');
        return;
      }

      let addedCount = 0;
      for (let i = 0; i < rows.length; i++) {
        const row = rows[i];
        const name = (row.Nama || row.nama || row['Nama Lengkap'] || row.name || '').toString().trim();
        const nis = (row.NIS || row.nis || row.Identitas || '').toString().trim();
        const classLabel = (row.Kelas || row.kelas || row.class || '').toString().trim();
        const customCode = (row['Kode Akses'] || row.kode_akses || row.accessCode || '')
          .toString()
          .trim()
          .toUpperCase();

        if (!name) continue;

        let matchedClass = classes.find(
          (c) => c.name.toLowerCase() === classLabel.toLowerCase()
        );
        if (!matchedClass && classLabel) {
          const newClsRef = await addDoc(collection(db, 'classes'), {
            name: classLabel,
            createdAt: new Date().toISOString(),
          });
          matchedClass = { id: newClsRef.id, name: classLabel };
        }
        const targetClassId = matchedClass?.id || classes[0]?.id || '';
        if (!targetClassId) continue;

        const accessCode =
          customCode || generateAccessCode(matchedClass?.name || 'KLS', students.length + addedCount + 1);

        await addDoc(collection(db, 'students'), {
          name,
          nis,
          classId: targetClassId,
          accessCode,
          createdAt: new Date().toISOString(),
        });
        addedCount += 1;
      }

      showToast('success', `Berhasil mengimpor ${addedCount} data siswa dari Excel.`);
    } catch (err) {
      console.error(err);
      showToast('error', 'Gagal memproses file Excel. Pastikan format .xlsx atau .csv valid.');
    } finally {
      e.target.value = '';
    }
  };

  const handleAddBankQuestionToForm = (bankQ) => {
    const exists = assessmentForm.questions.some((q) => q.id === bankQ.id);
    if (exists) {
      showToast('info', 'Pertanyaan tersebut sudah masuk ke daftar asesmen ini.');
      return;
    }
    setAssessmentForm((prev) => ({
      ...prev,
      questions: [...prev.questions, { ...bankQ }],
    }));
  };

  const handleAddCustomQuestion = () => {
    if (!customQuestionText.trim()) return;
    const newQ = {
      id: `q-custom-${Date.now()}`,
      aspect: customQuestionAspect,
      text: customQuestionText.trim(),
      maxChoices: Number(customQuestionMax) || 2,
      required: Boolean(customQuestionRequired),
    };
    setAssessmentForm((prev) => ({
      ...prev,
      questions: [...prev.questions, newQ],
    }));
    setCustomQuestionText('');
  };

  const handleUpdateQuestionInForm = (qId, patch) => {
    setAssessmentForm((prev) => ({
      ...prev,
      questions: prev.questions.map((q) => (q.id === qId ? { ...q, ...patch } : q)),
    }));
  };

  const handleRemoveQuestionFromForm = (qId) => {
    setAssessmentForm((prev) => ({
      ...prev,
      questions: prev.questions.filter((q) => q.id !== qId),
    }));
  };

  const handleSaveAssessment = async (e) => {
    e.preventDefault();
    if (!assessmentForm.title.trim() || !assessmentForm.classId) {
      showToast('error', 'Judul asesmen dan kelas sasaran wajib diisi.');
      return;
    }
    if (assessmentForm.questions.length === 0) {
      showToast('error', 'Tambahkan minimal satu pertanyaan sosiometri.');
      return;
    }

    const cls = classes.find((c) => c.id === assessmentForm.classId);
    const payload = {
      title: assessmentForm.title.trim(),
      classId: assessmentForm.classId,
      code: assessmentForm.code || generateAssessmentCode(cls?.name || assessmentForm.title),
      description: assessmentForm.description.trim(),
      instructions: assessmentForm.instructions.trim(),
      maxChoicesPerQuestion: Number(assessmentForm.maxChoicesPerQuestion) || 3,
      startDate: assessmentForm.startDate,
      endDate: assessmentForm.endDate,
      status: assessmentForm.status,
      questions: assessmentForm.questions,
    };

    try {
      if (assessmentForm.id) {
        await updateDoc(doc(db, 'assessments', assessmentForm.id), payload);
        showToast('success', `Asesmen "${payload.title}" diperbarui.`);
      } else {
        const docRef = await addDoc(collection(db, 'assessments'), {
          ...payload,
          createdAt: new Date().toISOString(),
        });
        setSelectedResultAssessmentId(docRef.id);
        showToast('success', `Asesmen "${payload.title}" berhasil dibuat.`);
      }
      setAssessmentForm({
        id: null,
        title: '',
        classId: assessmentForm.classId,
        description: '',
        instructions:
          'Pilihlah teman sekelas yang sesuai dengan setiap pernyataan di bawah ini secara jujur dan objektif. Jawaban Anda bersifat rahasia dan hanya digunakan untuk layanan Bimbingan dan Konseling.',
        maxChoicesPerQuestion: 3,
        startDate: formatDateInput(0),
        endDate: formatDateInput(7),
        status: 'aktif',
        questions: [{ ...BANK_SOAL_SOSIOMETRI[0] }, { ...BANK_SOAL_SOSIOMETRI[2] }],
      });
    } catch (err) {
      showToast('error', 'Gagal menyimpan asesmen.');
    }
  };

  const handleToggleAssessmentStatus = async (asm, nextStatus) => {
    try {
      await updateDoc(doc(db, 'assessments', asm.id), { status: nextStatus });
      showToast('success', `Status asesmen "${asm.title}" diubah menjadi ${nextStatus.toUpperCase()}.`);
    } catch (err) {
      showToast('error', 'Gagal mengubah status asesmen.');
    }
  };

  const handleDeleteAssessment = async (asm) => {
    if (!window.confirm(`Hapus asesmen "${asm.title}" beserta seluruh data jawabannya?`)) return;
    try {
      const relatedResps = responses.filter((r) => r.assessmentId === asm.id);
      const batch = writeBatch(db);
      batch.delete(doc(db, 'assessments', asm.id));
      relatedResps.forEach((r) => batch.delete(doc(db, 'responses', r.id)));
      await batch.commit();
      showToast('info', `Asesmen "${asm.title}" dihapus.`);
    } catch (err) {
      showToast('error', 'Gagal menghapus asesmen.');
    }
  };

  const handleReopenStudentAccess = async (assessmentId, studentId, studentName) => {
    const existing = responses.find(
      (r) => r.assessmentId === assessmentId && r.studentId === studentId
    );
    if (!existing) return;
    if (
      !window.confirm(
        `Buka kembali akses pengisian untuk "${studentName}"? Jawaban sebelumnya akan direset agar siswa bisa mengisi ulang.`
      )
    ) {
      return;
    }
    try {
      await deleteDoc(doc(db, 'responses', existing.id));
      showToast('success', `Akses pengisian untuk ${studentName} telah dibuka kembali.`);
    } catch (err) {
      showToast('error', 'Gagal membuka kembali akses siswa.');
    }
  };

  const startTakingAssessment = (asm) => {
    const initial = {};
    (asm.questions || []).forEach((q) => {
      initial[q.id] = [];
    });
    setStudentAnswers(initial);
    setReviewBeforeSubmit(false);
    setSubmittedSuccessMessage('');
    setTakingAssessment(asm);
  };

  const toggleStudentChoice = (question, targetStudentId) => {
    if (!activeStudent || targetStudentId === activeStudent.id) return;
    const maxAllowed = Number(question.maxChoices || takingAssessment?.maxChoicesPerQuestion || 3);
    setStudentAnswers((prev) => {
      const currentList = prev[question.id] || [];
      if (currentList.includes(targetStudentId)) {
        return {
          ...prev,
          [question.id]: currentList.filter((id) => id !== targetStudentId),
        };
      }
      if (currentList.length >= maxAllowed) {
        showToast('info', `Maksimal ${maxAllowed} pilihan teman pada pertanyaan ini.`);
        return prev;
      }
      return {
        ...prev,
        [question.id]: [...currentList, targetStudentId],
      };
    });
  };

  const handleSubmitStudentAnswers = async () => {
    if (!takingAssessment || !activeStudent) return;

    for (const q of takingAssessment.questions || []) {
      const chosen = studentAnswers[q.id] || [];
      if (q.required && chosen.length === 0) {
        showToast('error', `Pertanyaan wajib belum dijawab: "${q.text}"`);
        setReviewBeforeSubmit(false);
        return;
      }
    }

    const alreadySubmitted = responses.some(
      (r) => r.assessmentId === takingAssessment.id && r.studentId === activeStudent.id
    );
    if (alreadySubmitted) {
      showToast('error', 'Anda sudah mengirimkan jawaban untuk asesmen ini.');
      return;
    }

    setSubmittingAnswer(true);
    try {
      await addDoc(collection(db, 'responses'), {
        assessmentId: takingAssessment.id,
        studentId: activeStudent.id,
        classId: activeStudent.classId,
        choicesByQuestion: studentAnswers,
        submittedAt: new Date().toISOString(),
      });
      setTakingAssessment(null);
      setReviewBeforeSubmit(false);
      setSubmittedSuccessMessage('Terima kasih! Jawaban sosiometri kamu berhasil dikirim.');
    } catch (err) {
      console.error(err);
      showToast('error', 'Gagal mengirim jawaban. Silakan coba lagi.');
    } finally {
      setSubmittingAnswer(false);
    }
  };

  const selectedAssessmentObj = useMemo(
    () => assessments.find((a) => a.id === selectedResultAssessmentId) || null,
    [assessments, selectedResultAssessmentId]
  );

  const analysisData = useMemo(() => {
    if (!selectedAssessmentObj) {
      return {
        classStudents: [],
        asmResponses: [],
        rows: [],
        topChosen: [],
        midChosen: [],
        lowChosen: [],
        zeroChosen: [],
        mutualPairs: [],
        unreciprocatedPairs: [],
      };
    }

    const classStudents = students.filter((s) => s.classId === selectedAssessmentObj.classId);
    const asmResponses = responses.filter((r) => r.assessmentId === selectedAssessmentObj.id);
    const studentNameMap = {};
    classStudents.forEach((s) => {
      studentNameMap[s.id] = s.name;
    });

    const givenCount = {};
    const receivedCount = {};
    const chosenByStudent = {};
    const choosersOfStudent = {};
    const perQuestionDetail = {};

    classStudents.forEach((s) => {
      givenCount[s.id] = 0;
      receivedCount[s.id] = 0;
      chosenByStudent[s.id] = new Set();
      choosersOfStudent[s.id] = new Set();
      perQuestionDetail[s.id] = {};
    });

    const activeQIds =
      selectedQuestionFilter === 'ALL'
        ? (selectedAssessmentObj.questions || []).map((q) => q.id)
        : [selectedQuestionFilter];

    asmResponses.forEach((resp) => {
      const chooserId = resp.studentId;
      if (!studentNameMap[chooserId]) return;
      const choicesByQ = resp.choicesByQuestion || {};

      activeQIds.forEach((qId) => {
        const targets = choicesByQ[qId] || [];
        const targetNames = [];
        targets.forEach((tId) => {
          if (tId !== chooserId && studentNameMap[tId]) {
            givenCount[chooserId] = (givenCount[chooserId] || 0) + 1;
            receivedCount[tId] = (receivedCount[tId] || 0) + 1;
            chosenByStudent[chooserId].add(tId);
            choosersOfStudent[tId].add(chooserId);
            targetNames.push(studentNameMap[tId]);
          }
        });
        perQuestionDetail[chooserId][qId] = targetNames;
      });
    });

    const rows = classStudents.map((st, idx) => ({
      no: idx + 1,
      id: st.id,
      name: st.name,
      nis: st.nis,
      given: givenCount[st.id] || 0,
      received: receivedCount[st.id] || 0,
      chosenNames: Array.from(chosenByStudent[st.id] || []).map((id) => studentNameMap[id]),
      chooserNames: Array.from(choosersOfStudent[st.id] || []).map((id) => studentNameMap[id]),
      perQuestionDetail: perQuestionDetail[st.id] || {},
    }));

    const sortedByRec = [...rows].sort((a, b) => b.received - a.received);
    const maxRec = sortedByRec[0]?.received || 0;

    const topChosen =
      maxRec > 0 ? sortedByRec.filter((r) => r.received === maxRec && r.received > 0) : [];
    const zeroChosen = sortedByRec.filter((r) => r.received === 0);
    const positiveRows = sortedByRec.filter((r) => r.received > 0 && r.received < maxRec);
    const midChosen = positiveRows.filter((r) => r.received >= 2);
    const lowChosen = positiveRows.filter((r) => r.received < 2);

    const mutualPairs = [];
    const unreciprocatedPairs = [];
    const seenMutual = new Set();

    classStudents.forEach((a) => {
      const aChoices = chosenByStudent[a.id] || new Set();
      aChoices.forEach((bId) => {
        const bChoices = chosenByStudent[bId] || new Set();
        if (bChoices.has(a.id)) {
          const pairKey = [a.id, bId].sort().join('--');
          if (!seenMutual.has(pairKey)) {
            seenMutual.add(pairKey);
            mutualPairs.push(`${studentNameMap[a.id]} ↔ ${studentNameMap[bId]}`);
          }
        } else {
          unreciprocatedPairs.push(`${studentNameMap[a.id]} → ${studentNameMap[bId]}`);
        }
      });
    });

    return {
      classStudents,
      asmResponses,
      rows,
      topChosen,
      midChosen,
      lowChosen,
      zeroChosen,
      mutualPairs,
      unreciprocatedPairs,
    };
  }, [selectedAssessmentObj, students, responses, selectedQuestionFilter]);

  const handleExportExcel = () => {
    if (!selectedAssessmentObj) return;
    const sheetRows = analysisData.rows.map((r) => ({
      No: r.no,
      'Nama Siswa': r.name,
      NIS: r.nis || '-',
      'Pilihan Diberikan': r.given,
      'Pilihan Diterima': r.received,
      'Teman yang Dipilih': r.chosenNames.join(', ') || '-',
      'Pemilih Siswa Ini': r.chooserNames.join(', ') || '-',
    }));
    const ws = XLSX.utils.json_to_sheet(sheetRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Tabulasi Sosiometri');
    XLSX.writeFile(wb, `Sosiometri-${selectedAssessmentObj.code || 'Laporan'}.xlsx`);
  };

  const handlePrintOrPdf = () => {
    window.print();
  };

  const handleCopyShareLink = (asm) => {
    const url = `${window.location.origin}${window.location.pathname}?asm=${encodeURIComponent(asm.code || asm.id)}`;
    const cls = classes.find((c) => c.id === asm.classId);
    const msg = `Assalamu'alaikum / Halo siswa kelas ${cls?.name || ''}, silakan ikuti Asesmen Sosiometri BK "${asm.title}" melalui tautan ${url} (Kode Asesmen: ${asm.code}) dan masuk menggunakan kode akses pribadi masing-masing.`;
    navigator.clipboard?.writeText(msg);
    setCopiedShareId(asm.id);
    showToast('success', 'Pesan & tautan asesmen siap dibagikan ke WhatsApp telah disalin.');
    setTimeout(() => setCopiedShareId(null), 2500);
  };

  const dashboardStats = useMemo(() => {
    const activeAssessments = assessments.filter((a) => a.status === 'aktif');
    const submittedPairs = new Set(responses.map((r) => `${r.assessmentId}::${r.studentId}`));
    let totalTargetPairs = 0;
    let totalSubmittedOnActiveOrAll = 0;

    assessments.forEach((asm) => {
      const clsStudents = students.filter((s) => s.classId === asm.classId);
      totalTargetPairs += clsStudents.length;
      clsStudents.forEach((st) => {
        if (submittedPairs.has(`${asm.id}::${st.id}`)) {
          totalSubmittedOnActiveOrAll += 1;
        }
      });
    });

    const totalNotSubmitted = Math.max(0, totalTargetPairs - totalSubmittedOnActiveOrAll);

    return {
      classCount: classes.length,
      studentCount: students.length,
      assessmentCount: assessments.length,
      activeAssessmentCount: activeAssessments.length,
      submittedCount: totalSubmittedOnActiveOrAll,
      notSubmittedCount: totalNotSubmitted,
    };
  }, [classes, students, assessments, responses]);

  const filteredStudents = useMemo(() => {
    return students.filter((st) => {
      const matchClass = selectedClassFilter === 'ALL' || st.classId === selectedClassFilter;
      const q = studentSearch.trim().toLowerCase();
      const matchQuery =
        !q ||
        (st.name || '').toLowerCase().includes(q) ||
        (st.nis || '').toLowerCase().includes(q) ||
        (st.accessCode || '').toLowerCase().includes(q);
      return matchClass && matchQuery;
    });
  }, [students, selectedClassFilter, studentSearch]);

  const availableStudentAssessments = useMemo(() => {
    if (!activeStudent) return [];
    return assessments.filter((a) => a.classId === activeStudent.classId && a.status === 'aktif');
  }, [assessments, activeStudent]);

  const classStudentsForTaking = useMemo(() => {
    if (!activeStudent) return [];
    return students.filter(
      (s) => s.classId === activeStudent.classId && s.id !== activeStudent.id
    );
  }, [students, activeStudent]);

  if (view === 'landing') {
    return (
      <div className="min-h-screen bg-gradient-to-b from-sky-50 via-white to-indigo-50/50 text-slate-800 flex flex-col">
        <header className="border-b border-sky-100 bg-white/80 backdrop-blur sticky top-0 z-20">
          <div className="max-w-6xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between">
            <div className="flex items-center gap-2.5">
              <div className="w-10 h-10 rounded-xl bg-gradient-to-tr from-sky-500 to-cyan-400 text-white flex items-center justify-center shadow-sm">
                <Network className="w-5 h-5" />
              </div>
              <div>
                <span className="font-bold text-lg tracking-tight text-slate-900">
                  SOSIOMETRI BK
                </span>
                <p className="text-[11px] text-sky-600 font-medium hidden sm:block">
                  Bimbingan &amp; Konseling Sekolah
                </p>
              </div>
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={handleSeedDemoData}
                disabled={seedingDemo}
                className="inline-flex items-center gap-1.5 text-xs sm:text-sm font-medium px-3 py-2 rounded-xl bg-amber-50 text-amber-800 border border-amber-200 hover:bg-amber-100 transition"
              >
                <Sparkles className="w-4 h-4 text-amber-600" />
                {seedingDemo ? 'Menyimpan...' : 'Isi Data Simulasi Sekolah'}
              </button>
            </div>
          </div>
        </header>

        {bannerNotice && (
          <div className="max-w-4xl w-full mx-auto px-4 pt-4">
            <div
              className={`p-3.5 rounded-xl border text-sm flex items-center gap-2.5 ${
                bannerNotice.type === 'success'
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                  : bannerNotice.type === 'error'
                  ? 'bg-rose-50 border-rose-200 text-rose-800'
                  : 'bg-sky-50 border-sky-200 text-sky-800'
              }`}
            >
              <Info className="w-4 h-4 shrink-0" />
              <span>{bannerNotice.message}</span>
            </div>
          </div>
        )}

        <main className="flex-1 max-w-6xl mx-auto px-4 sm:px-6 py-12 sm:py-16">
          <div className="text-center max-w-3xl mx-auto space-y-5">
            <div className="inline-flex items-center gap-2 px-3.5 py-1.5 rounded-full bg-sky-100/80 text-sky-700 text-xs font-semibold">
              <HeartHandshake className="w-4 h-4" />
              Asesmen Hubungan Sosial Antarsiswa
            </div>

            <h1 className="text-3xl sm:text-5xl font-extrabold tracking-tight text-slate-900 leading-tight">
              SOSIOMETRI BK
            </h1>

            <p className="text-base sm:text-lg text-slate-600 leading-relaxed">
              Platform digital untuk membantu guru Bimbingan dan Konseling memetakan hubungan sosial siswa melalui asesmen sosiometri.
            </p>

            <div className="pt-4 flex flex-col sm:flex-row items-center justify-center gap-4">
              <button
                type="button"
                onClick={() => setView('teacher-login')}
                className="w-full sm:w-auto inline-flex items-center justify-center gap-2.5 px-6 py-3.5 rounded-2xl bg-sky-600 hover:bg-sky-700 text-white font-semibold shadow-sm transition cursor-pointer"
              >
                <ShieldCheck className="w-5 h-5" />
                Masuk sebagai Guru BK
              </button>

              <button
                type="button"
                onClick={() => setView('student-login')}
                className="w-full sm:w-auto inline-flex items-center justify-center gap-2.5 px-6 py-3.5 rounded-2xl bg-white hover:bg-sky-50 text-sky-700 font-semibold border-2 border-sky-200 transition cursor-pointer"
              >
                <GraduationCap className="w-5 h-5" />
                Masuk sebagai Siswa
              </button>
            </div>
          </div>

          <div className="mt-14 grid grid-cols-1 md:grid-cols-3 gap-6">
            <div className="bg-white p-6 rounded-2xl border border-sky-100 shadow-xs space-y-2.5">
              <div className="w-10 h-10 rounded-xl bg-sky-100 text-sky-700 flex items-center justify-center">
                <BookOpen className="w-5 h-5" />
              </div>
              <h2 className="font-bold text-slate-900">Apa Itu Sosiometri?</h2>
              <p className="text-sm text-slate-600 leading-relaxed">
                Sosiometri adalah metode asesmen untuk melihat pola pilihan, ketertarikan, kerja sama, serta dinamika hubungan sosial antaranggota kelompok di dalam kelas secara terstruktur.
              </p>
            </div>

            <div className="bg-white p-6 rounded-2xl border border-sky-100 shadow-xs space-y-2.5">
              <div className="w-10 h-10 rounded-xl bg-emerald-100 text-emerald-700 flex items-center justify-center">
                <Network className="w-5 h-5" />
              </div>
              <h2 className="font-bold text-slate-900">Tabulasi &amp; Sosiogram Otomatis</h2>
              <p className="text-sm text-slate-600 leading-relaxed">
                Mengolah jawaban siswa menjadi tabel tabulasi, diagram jaringan sosiogram interaktif, pilihan timbal balik, serta deteksi siswa yang belum memperoleh pilihan.
              </p>
            </div>

            <div className="bg-white p-6 rounded-2xl border border-sky-100 shadow-xs space-y-2.5">
              <div className="w-10 h-10 rounded-xl bg-indigo-100 text-indigo-700 flex items-center justify-center">
                <Lock className="w-5 h-5" />
              </div>
              <h2 className="font-bold text-slate-900">Akses Kode Pribadi &amp; Rahasia</h2>
              <p className="text-sm text-slate-600 leading-relaxed">
                Siswa cukup memasukkan kode akses pribadi dari Guru BK—identitas muncul otomatis tanpa pilih nama manual, dan jawaban dijaga kerahasiaannya.
              </p>
            </div>
          </div>
        </main>

        <footer className="border-t border-sky-100 bg-white py-5 text-center text-xs text-slate-500">
          SOSIOMETRI BK • Layanan Bimbingan dan Konseling Sekolah
        </footer>
      </div>
    );
  }

  if (view === 'teacher-login') {
    return (
      <div className="min-h-screen bg-gradient-to-br from-sky-50 via-white to-cyan-50 flex items-center justify-center p-4">
        <div className="w-full max-w-md bg-white rounded-3xl border border-sky-100 shadow-sm p-6 sm:p-8 space-y-6">
          <button
            type="button"
            onClick={() => setView('landing')}
            className="inline-flex items-center gap-1.5 text-sm text-slate-600 hover:text-sky-700"
          >
            <ArrowLeft className="w-4 h-4" />
            Kembali ke Beranda
          </button>

          <div className="space-y-1.5">
            <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-sky-100 text-sky-700 text-xs font-semibold">
              <ShieldCheck className="w-3.5 h-3.5" />
              Portal Admin Guru BK
            </div>
            <h1 className="text-2xl font-bold text-slate-900">
              {isRegisterMode ? 'Daftar Akun Guru BK' : 'Masuk Akun Guru BK'}
            </h1>
            <p className="text-sm text-slate-500">
              Kelola kelas, data siswa, kode akses, asesmen, dan laporan sosiometri.
            </p>
          </div>

          {teacherAuthError && (
            <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 text-rose-700 text-xs flex items-start gap-2">
              <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
              <span>{teacherAuthError}</span>
            </div>
          )}

          <form onSubmit={handleTeacherAuthSubmit} className="space-y-4">
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Email Guru BK
              </label>
              <input
                type="email"
                required
                value={teacherEmail}
                onChange={(e) => setTeacherEmail(e.target.value)}
                placeholder="gurubk@sekolah.sch.id"
                className="w-full px-3.5 py-2.5 rounded-xl border border-slate-200 focus:outline-none focus:border-sky-500 text-sm"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Kata Sandi
              </label>
              <input
                type="password"
                required
                value={teacherPassword}
                onChange={(e) => setTeacherPassword(e.target.value)}
                placeholder="••••••••"
                className="w-full px-3.5 py-2.5 rounded-xl border border-slate-200 focus:outline-none focus:border-sky-500 text-sm"
              />
            </div>

            <button
              type="submit"
              disabled={teacherAuthLoading}
              className="w-full py-3 rounded-xl bg-sky-600 hover:bg-sky-700 text-white font-semibold text-sm transition cursor-pointer"
            >
              {teacherAuthLoading
                ? 'Memproses...'
                : isRegisterMode
                ? 'Buat Akun Guru BK'
                : 'Masuk ke Dashboard'}
            </button>
          </form>

          <div className="pt-2 border-t border-slate-100 flex flex-col gap-2.5 text-center">
            <button
              type="button"
              onClick={() => {
                setIsRegisterMode((v) => !v);
                setTeacherAuthError('');
              }}
              className="text-xs font-medium text-sky-700 hover:underline"
            >
              {isRegisterMode
                ? 'Sudah punya akun Guru BK? Masuk di sini'
                : 'Belum punya akun Guru BK? Daftarkan akun baru'}
            </button>

            <button
              type="button"
              onClick={handleSeedDemoData}
              disabled={seedingDemo}
              className="inline-flex items-center justify-center gap-1.5 text-xs font-medium py-2 px-3 rounded-xl bg-amber-50 text-amber-800 border border-amber-200 hover:bg-amber-100"
            >
              <Sparkles className="w-3.5 h-3.5" />
              {seedingDemo ? 'Mengisi...' : 'Isi Data Simulasi Sekolah ke Database'}
            </button>
          </div>
        </div>
      </div>
    );
  }

  if (view === 'student-login') {
    return (
      <div className="min-h-screen bg-gradient-to-br from-sky-50 via-white to-indigo-50 flex items-center justify-center p-4">
        <div className="w-full max-w-md bg-white rounded-3xl border border-sky-100 shadow-sm p-6 sm:p-8 space-y-6">
          <button
            type="button"
            onClick={() => setView('landing')}
            className="inline-flex items-center gap-1.5 text-sm text-slate-600 hover:text-sky-700"
          >
            <ArrowLeft className="w-4 h-4" />
            Kembali ke Beranda
          </button>

          <div className="space-y-1.5">
            <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-cyan-100 text-cyan-800 text-xs font-semibold">
              <KeyRound className="w-3.5 h-3.5" />
              Portal Pengisian Siswa
            </div>
            <h1 className="text-2xl font-bold text-slate-900">Masuk dengan Kode Akses</h1>
            <p className="text-sm text-slate-500">
              Masukkan kode akses pribadi yang diberikan oleh Guru BK. Identitas nama dan kelas Anda akan muncul otomatis.
            </p>
          </div>

          {studentLoginError && (
            <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 text-rose-700 text-xs flex items-start gap-2">
              <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
              <span>{studentLoginError}</span>
            </div>
          )}

          <form onSubmit={handleStudentAccessLogin} className="space-y-4">
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Kode Akses Pribadi Siswa
              </label>
              <input
                type="text"
                required
                value={studentAccessInput}
                onChange={(e) => setStudentAccessInput(e.target.value.toUpperCase())}
                placeholder="Contoh: BK-XIA-1001"
                className="w-full px-4 py-3 rounded-xl border border-sky-200 focus:outline-none focus:border-sky-500 text-base font-mono uppercase tracking-wider text-center"
              />
            </div>

            <button
              type="submit"
              disabled={studentLoginLoading}
              className="w-full py-3 rounded-xl bg-sky-600 hover:bg-sky-700 text-white font-semibold text-sm transition cursor-pointer"
            >
              {studentLoginLoading ? 'Memverifikasi Kode...' : 'Verifikasi & Masuk'}
            </button>
          </form>

          <div className="rounded-2xl bg-sky-50/80 border border-sky-100 p-3.5 text-xs text-slate-600 space-y-1">
            <p className="font-semibold text-sky-900">Catatan untuk Siswa:</p>
            <p>• Tidak perlu membuat akun atau mengetik nama sendiri.</p>
            <p>• Jawaban bersifat rahasia dan hanya dilihat oleh Guru BK.</p>
          </div>
        </div>
      </div>
    );
  }

  if (view === 'student-app' && activeStudent) {
    const studentClassObj = classes.find((c) => c.id === activeStudent.classId);

    return (
      <div className="min-h-screen bg-gradient-to-b from-sky-50 via-white to-slate-50 text-slate-800">
        <header className="bg-white border-b border-sky-100 sticky top-0 z-20">
          <div className="max-w-3xl mx-auto px-4 h-16 flex items-center justify-between">
            <div className="flex items-center gap-2.5">
              <div className="w-9 h-9 rounded-xl bg-sky-600 text-white flex items-center justify-center">
                <GraduationCap className="w-5 h-5" />
              </div>
              <div>
                <p className="font-bold text-sm text-slate-900">SOSIOMETRI BK</p>
                <p className="text-[11px] text-slate-500">Portal Siswa</p>
              </div>
            </div>

            <button
              type="button"
              onClick={handleStudentLogout}
              className="inline-flex items-center gap-1.5 text-xs font-semibold px-3 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700"
            >
              <LogOut className="w-3.5 h-3.5" />
              Keluar
            </button>
          </div>
        </header>

        <main className="max-w-3xl mx-auto px-4 py-6 space-y-6">
          {bannerNotice && (
            <div
              className={`p-3.5 rounded-xl border text-sm flex items-center gap-2 ${
                bannerNotice.type === 'error'
                  ? 'bg-rose-50 border-rose-200 text-rose-800'
                  : 'bg-sky-50 border-sky-200 text-sky-800'
              }`}
            >
              <Info className="w-4 h-4 shrink-0" />
              <span>{bannerNotice.message}</span>
            </div>
          )}

          {submittedSuccessMessage && (
            <div className="p-5 rounded-2xl bg-emerald-50 border border-emerald-200 text-emerald-900 flex items-start gap-3">
              <CheckCircle2 className="w-6 h-6 text-emerald-600 shrink-0 mt-0.5" />
              <div className="space-y-1">
                <p className="font-bold text-base">{submittedSuccessMessage}</p>
                <p className="text-xs text-emerald-700">
                  Jawaban Anda telah tersimpan secara rahasia. Anda tidak dapat mengubah identitas maupun melihat jawaban atau sosiogram siswa lain.
                </p>
              </div>
            </div>
          )}

          <div className="bg-white rounded-2xl border border-sky-200 p-5 shadow-2xs flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
            <div className="space-y-1">
              <span className="text-[11px] font-semibold uppercase tracking-wider text-sky-600">
                Selamat Datang! Identitas Terverifikasi Otomatis
              </span>
              <h1 className="text-xl font-bold text-slate-900">Nama: {activeStudent.name}</h1>
              <p className="text-sm font-medium text-slate-600">
                Kelas: <span className="font-bold text-sky-700">{studentClassObj?.name || '-'}</span> • Kode:{' '}
                <span className="font-mono text-xs bg-slate-100 px-2 py-0.5 rounded">
                  {activeStudent.accessCode}
                </span>
              </p>
            </div>
            <div className="inline-flex items-center gap-1.5 text-xs bg-sky-50 text-sky-700 px-3 py-1.5 rounded-xl border border-sky-100 self-start sm:self-center">
              <Lock className="w-3.5 h-3.5" />
              Identitas Terkunci
            </div>
          </div>

          {takingAssessment ? (
            <div className="bg-white rounded-2xl border border-sky-200 p-5 sm:p-6 space-y-6">
              <div className="flex items-center justify-between gap-2 border-b border-slate-100 pb-4">
                <div>
                  <span className="text-xs font-semibold text-sky-600">
                    Pengisian Angket Sosiometri
                  </span>
                  <h2 className="text-xl font-bold text-slate-900">{takingAssessment.title}</h2>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    setTakingAssessment(null);
                    setReviewBeforeSubmit(false);
                  }}
                  className="text-xs font-semibold text-slate-600 hover:text-slate-900 px-3 py-1.5 rounded-lg bg-slate-100"
                >
                  Batal
                </button>
              </div>

              <div className="bg-sky-50/70 border border-sky-100 rounded-xl p-4 text-sm text-slate-700">
                <p className="font-semibold text-sky-900 mb-1">Petunjuk Pengisian:</p>
                <p>{takingAssessment.instructions}</p>
              </div>

              {!reviewBeforeSubmit ? (
                <div className="space-y-6">
                  {(takingAssessment.questions || []).map((q, qIdx) => {
                    const selectedIds = studentAnswers[q.id] || [];
                    const maxAllowed = Number(
                      q.maxChoices || takingAssessment.maxChoicesPerQuestion || 3
                    );

                    return (
                      <div
                        key={q.id}
                        className="p-4 sm:p-5 rounded-2xl border border-slate-200 bg-white space-y-3.5"
                      >
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <span className="text-xs font-bold px-2.5 py-1 rounded-full bg-sky-100 text-sky-800">
                            Aspek {q.aspect} • Pertanyaan {qIdx + 1}
                          </span>
                          <span className="text-xs font-semibold text-slate-600">
                            Dipilih: <strong>{selectedIds.length}</strong> / Maks. {maxAllowed} teman
                          </span>
                        </div>

                        <p className="font-semibold text-slate-900 text-sm sm:text-base">
                          {q.text} {q.required && <span className="text-rose-500">*</span>}
                        </p>

                        <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 pt-1">
                          {classStudentsForTaking.map((peer) => {
                            const isChecked = selectedIds.includes(peer.id);
                            return (
                              <button
                                key={peer.id}
                                type="button"
                                onClick={() => toggleStudentChoice(q, peer.id)}
                                className={`flex items-center justify-between p-3 rounded-xl border text-left text-sm transition cursor-pointer ${
                                  isChecked
                                    ? 'bg-sky-600 text-white border-sky-600 font-semibold shadow-2xs'
                                    : 'bg-slate-50/70 hover:bg-sky-50 text-slate-800 border-slate-200'
                                }`}
                              >
                                <span>{peer.name}</span>
                                <span
                                  className={`w-5 h-5 rounded-md flex items-center justify-center text-xs border ${
                                    isChecked
                                      ? 'bg-white text-sky-700 border-white'
                                      : 'bg-white border-slate-300 text-transparent'
                                  }`}
                                >
                                  ✓
                                </span>
                              </button>
                            );
                          })}
                        </div>
                      </div>
                    );
                  })}

                  <div className="flex justify-end pt-2">
                    <button
                      type="button"
                      onClick={() => setReviewBeforeSubmit(true)}
                      className="w-full sm:w-auto px-6 py-3 rounded-xl bg-sky-600 hover:bg-sky-700 text-white font-semibold text-sm cursor-pointer"
                    >
                      Tinjau Jawaban Sebelum Dikirim
                    </button>
                  </div>
                </div>
              ) : (
                <div className="space-y-5">
                  <div className="p-4 rounded-xl bg-amber-50 border border-amber-200 text-amber-900 text-sm">
                    Periksa kembali pilihan teman Anda. Setelah dikirim, jawaban tidak dapat diubah lagi kecuali dibuka kembali oleh Guru BK.
                  </div>

                  <div className="space-y-3">
                    {(takingAssessment.questions || []).map((q, idx) => {
                      const chosenNames = (studentAnswers[q.id] || []).map(
                        (id) => classStudentsForTaking.find((s) => s.id === id)?.name || ''
                      );
                      return (
                        <div key={q.id} className="p-4 rounded-xl border border-slate-200 space-y-1">
                          <p className="text-xs font-semibold text-slate-500">
                            Pertanyaan {idx + 1} ({q.aspect})
                          </p>
                          <p className="text-sm font-semibold text-slate-900">{q.text}</p>
                          <p className="text-sm text-sky-700 font-medium pt-1">
                            Pilihan Anda: {chosenNames.length > 0 ? chosenNames.join(', ') : '(Tidak ada pilihan)'}
                          </p>
                        </div>
                      );
                    })}
                  </div>

                  <div className="flex flex-col sm:flex-row items-center justify-between gap-3 pt-2">
                    <button
                      type="button"
                      onClick={() => setReviewBeforeSubmit(false)}
                      className="w-full sm:w-auto px-5 py-2.5 rounded-xl border border-slate-300 text-slate-700 font-semibold text-sm hover:bg-slate-50"
                    >
                      Ubah Pilihan
                    </button>
                    <button
                      type="button"
                      disabled={submittingAnswer}
                      onClick={handleSubmitStudentAnswers}
                      className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-6 py-3 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-sm cursor-pointer"
                    >
                      <Send className="w-4 h-4" />
                      {submittingAnswer ? 'Mengirim...' : 'Kirim Jawaban'}
                    </button>
                  </div>
                </div>
              )}
            </div>
          ) : (
            <div className="space-y-4">
              <h2 className="text-lg font-bold text-slate-900">
                Asesmen Sosiometri untuk Kelas {studentClassObj?.name || ''}
              </h2>

              {availableStudentAssessments.length === 0 ? (
                <div className="bg-white rounded-2xl border border-slate-200 p-8 text-center text-sm text-slate-500">
                  Belum ada asesmen aktif untuk kelas Anda saat ini.
                </div>
              ) : (
                <div className="grid grid-cols-1 gap-4">
                  {availableStudentAssessments.map((asm) => {
                    const alreadyDone = responses.some(
                      (r) => r.assessmentId === asm.id && r.studentId === activeStudent.id
                    );

                    return (
                      <div
                        key={asm.id}
                        className="bg-white rounded-2xl border border-sky-100 p-5 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4"
                      >
                        <div className="space-y-1">
                          <div className="flex items-center gap-2">
                            <span className="text-xs font-semibold px-2.5 py-0.5 rounded-full bg-emerald-100 text-emerald-800">
                              Aktif
                            </span>
                            <span className="text-xs text-slate-500">
                              {(asm.questions || []).length} Pertanyaan
                            </span>
                          </div>
                          <h3 className="font-bold text-slate-900 text-base">{asm.title}</h3>
                          {asm.description && (
                            <p className="text-xs text-slate-600">{asm.description}</p>
                          )}
                        </div>

                        {alreadyDone ? (
                          <span className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl bg-emerald-50 text-emerald-700 border border-emerald-200 text-xs font-bold shrink-0">
                            <CheckCircle2 className="w-4 h-4" />
                            Sudah Dikirim
                          </span>
                        ) : (
                          <button
                            type="button"
                            onClick={() => startTakingAssessment(asm)}
                            className="inline-flex items-center justify-center gap-2 px-5 py-2.5 rounded-xl bg-sky-600 hover:bg-sky-700 text-white text-sm font-semibold shrink-0 cursor-pointer"
                          >
                            MULAI PENGISIAN
                          </button>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          )}
        </main>
      </div>
    );
  }

  const navItems = [
    { id: 'dashboard', label: 'Dashboard', icon: BarChart3 },
    { id: 'students', label: 'Siswa & Kelas', icon: Users },
    { id: 'assessments', label: 'Asesmen & Soal', icon: ClipboardList },
    { id: 'results', label: 'Hasil & Sosiogram', icon: Network },
    { id: 'account', label: 'Akun Guru BK', icon: ShieldCheck },
  ];

  return (
    <div className="min-h-screen bg-slate-50/80 text-slate-800 flex flex-col">
      <header className="bg-white border-b border-sky-100 sticky top-0 z-20 print:hidden">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
              <img
                src="/logo-konselor.jpg.jpeg"
                alt="Logo Konselor"
                className="h-9 w-9 object-contain rounded-md"
              />
              <img
                src="/logo-unja.jpg.jpeg"
                alt="Logo Universitas Jambi"
                className="h-9 w-9 object-contain rounded-md"
              />
              <div>
                <span className="font-bold text-base sm:text-lg text-slate-900">SOSIOMETRI BK</span>
                <p className="text-[11px] text-sky-700 font-medium hidden sm:block">
                  Panel Guru Bimbingan &amp; Konseling
                </p>
              </div>
            </div>

          <div className="flex items-center gap-2">
            <span className="hidden md:inline-block text-xs text-slate-500 bg-slate-100 px-3 py-1.5 rounded-full">
              {authUser?.email || 'Sesi Guru BK'}
            </span>
            <button
              type="button"
              onClick={handleTeacherLogout}
              className="inline-flex items-center gap-1.5 text-xs font-semibold px-3 py-2 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 cursor-pointer"
            >
              <LogOut className="w-3.5 h-3.5" />
              Keluar
            </button>
          </div>
        </div>

        <div className="max-w-7xl mx-auto px-4 sm:px-6 flex items-center gap-1 overflow-x-auto pb-2 pt-1">
          {navItems.map((item) => {
            const Icon = item.icon;
            const active = teacherTab === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => setTeacherTab(item.id)}
                className={`inline-flex items-center gap-2 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold whitespace-nowrap transition cursor-pointer ${
                  active
                    ? 'bg-sky-600 text-white shadow-2xs'
                    : 'text-slate-600 hover:bg-sky-50 hover:text-sky-700'
                }`}
              >
                <Icon className="w-4 h-4" />
                {item.label}
              </button>
            );
          })}
        </div>
      </header>

      {bannerNotice && (
        <div className="max-w-7xl w-full mx-auto px-4 sm:px-6 pt-4 print:hidden">
          <div
            className={`p-3.5 rounded-xl border text-sm flex items-center gap-2.5 ${
              bannerNotice.type === 'success'
                ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                : bannerNotice.type === 'error'
                ? 'bg-rose-50 border-rose-200 text-rose-800'
                : 'bg-sky-50 border-sky-200 text-sky-800'
            }`}
          >
            <Info className="w-4 h-4 shrink-0" />
            <span>{bannerNotice.message}</span>
          </div>
        </div>
      )}

      <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 py-6 space-y-6">
        {teacherTab === 'dashboard' && (
          <div className="space-y-6">
            <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
              <div>
                <h1 className="text-2xl font-bold text-slate-900">Dashboard Guru BK</h1>
                <p className="text-sm text-slate-500">
                  Ringkasan kelas, siswa, asesmen sosiometri, serta progres pengisian real-time.
                </p>
              </div>
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={() => setTeacherTab('students')}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-white border border-sky-200 text-sky-700 text-xs font-semibold hover:bg-sky-50"
                >
                  <Plus className="w-4 h-4" />
                  Kelola Siswa &amp; Kelas
                </button>
                <button
                  type="button"
                  onClick={() => setTeacherTab('assessments')}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-sky-600 text-white text-xs font-semibold hover:bg-sky-700"
                >
                  <Plus className="w-4 h-4" />
                  Buat Asesmen Baru
                </button>
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
              <div className="bg-white p-5 rounded-2xl border border-sky-100 flex items-center justify-between">
                <div>
                  <p className="text-xs font-medium text-slate-500">Jumlah Kelas Dikelola</p>
                  <p className="text-2xl font-extrabold text-slate-900 mt-1">
                    {dashboardStats.classCount}
                  </p>
                </div>
                <div className="w-11 h-11 rounded-xl bg-sky-100 text-sky-700 flex items-center justify-center">
                  <BookOpen className="w-5 h-5" />
                </div>
              </div>

              <div className="bg-white p-5 rounded-2xl border border-sky-100 flex items-center justify-between">
                <div>
                  <p className="text-xs font-medium text-slate-500">Jumlah Seluruh Siswa</p>
                  <p className="text-2xl font-extrabold text-slate-900 mt-1">
                    {dashboardStats.studentCount}
                  </p>
                </div>
                <div className="w-11 h-11 rounded-xl bg-indigo-100 text-indigo-700 flex items-center justify-center">
                  <Users className="w-5 h-5" />
                </div>
              </div>

              <div className="bg-white p-5 rounded-2xl border border-sky-100 flex items-center justify-between">
                <div>
                  <p className="text-xs font-medium text-slate-500">Asesmen Telah Dibuat</p>
                  <p className="text-2xl font-extrabold text-slate-900 mt-1">
                    {dashboardStats.assessmentCount}
                  </p>
                </div>
                <div className="w-11 h-11 rounded-xl bg-cyan-100 text-cyan-700 flex items-center justify-center">
                  <ClipboardList className="w-5 h-5" />
                </div>
              </div>

              <div className="bg-white p-5 rounded-2xl border border-sky-100 flex items-center justify-between">
                <div>
                  <p className="text-xs font-medium text-slate-500">Asesmen Sedang Berlangsung</p>
                  <p className="text-2xl font-extrabold text-emerald-700 mt-1">
                    {dashboardStats.activeAssessmentCount}
                  </p>
                </div>
                <div className="w-11 h-11 rounded-xl bg-emerald-100 text-emerald-700 flex items-center justify-center">
                  <Activity className="w-5 h-5" />
                </div>
              </div>

              <div className="bg-white p-5 rounded-2xl border border-sky-100 flex items-center justify-between">
                <div>
                  <p className="text-xs font-medium text-slate-500">Siswa Sudah Mengisi</p>
                  <p className="text-2xl font-extrabold text-sky-700 mt-1">
                    {dashboardStats.submittedCount}
                  </p>
                </div>
                <div className="w-11 h-11 rounded-xl bg-sky-100 text-sky-700 flex items-center justify-center">
                  <UserCheck className="w-5 h-5" />
                </div>
              </div>

              <div className="bg-white p-5 rounded-2xl border border-sky-100 flex items-center justify-between">
                <div>
                  <p className="text-xs font-medium text-slate-500">Siswa Belum Mengisi</p>
                  <p className="text-2xl font-extrabold text-amber-700 mt-1">
                    {dashboardStats.notSubmittedCount}
                  </p>
                </div>
                <div className="w-11 h-11 rounded-xl bg-amber-100 text-amber-700 flex items-center justify-center">
                  <UserX className="w-5 h-5" />
                </div>
              </div>
            </div>

            <div className="bg-white rounded-2xl border border-sky-100 p-5 sm:p-6 space-y-4">
              <div className="flex items-center justify-between">
                <h2 className="font-bold text-slate-900 flex items-center gap-2">
                  <History className="w-4 h-4 text-sky-600" />
                  Riwayat &amp; Status Pengisian Asesmen (Real-Time)
                </h2>
              </div>

              {assessments.length === 0 ? (
                <p className="text-sm text-slate-500 py-4">
                  Belum ada asesmen. Silakan buat asesmen baru di tab <strong>Asesmen &amp; Soal</strong>.
                </p>
              ) : (
                <div className="overflow-x-auto">
                  <table className="w-full text-sm text-left">
                    <thead>
                      <tr className="border-b border-slate-200 text-xs text-slate-500 uppercase">
                        <th className="py-2.5 pr-4">Judul Asesmen</th>
                        <th className="py-2.5 px-4">Kelas</th>
                        <th className="py-2.5 px-4">Status</th>
                        <th className="py-2.5 px-4">Progres Siswa</th>
                        <th className="py-2.5 pl-4 text-right">Aksi</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {assessments.map((asm) => {
                        const cls = classes.find((c) => c.id === asm.classId);
                        const clsStudents = students.filter((s) => s.classId === asm.classId);
                        const asmResps = responses.filter((r) => r.assessmentId === asm.id);
                        const doneCount = asmResps.length;
                        const totalCount = clsStudents.length;

                        return (
                          <tr key={asm.id} className="hover:bg-sky-50/40">
                            <td className="py-3 pr-4 font-semibold text-slate-900">{asm.title}</td>
                            <td className="py-3 px-4">{cls?.name || '-'}</td>
                            <td className="py-3 px-4">
                              <span
                                className={`text-xs font-semibold px-2.5 py-1 rounded-full ${
                                  asm.status === 'aktif'
                                    ? 'bg-emerald-100 text-emerald-800'
                                    : asm.status === 'selesai'
                                    ? 'bg-slate-200 text-slate-700'
                                    : 'bg-amber-100 text-amber-800'
                                }`}
                              >
                                {asm.status}
                              </span>
                            </td>
                            <td className="py-3 px-4">
                              <span className="font-semibold text-sky-700">{doneCount}</span> /{' '}
                              {totalCount} siswa mengisi
                            </td>
                            <td className="py-3 pl-4 text-right">
                              <button
                                type="button"
                                onClick={() => {
                                  setSelectedResultAssessmentId(asm.id);
                                  setTeacherTab('results');
                                }}
                                className="inline-flex items-center gap-1 text-xs font-semibold text-sky-700 hover:underline cursor-pointer"
                              >
                                <Eye className="w-3.5 h-3.5" />
                                Lihat Hasil
                              </button>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          </div>
        )}

        {teacherTab === 'students' && (
          <div className="space-y-6">
            <div>
              <h1 className="text-2xl font-bold text-slate-900">Manajemen Kelas &amp; Data Siswa</h1>
              <p className="text-sm text-slate-500">
                Buat kelas, tambah siswa manual atau impor Excel, serta kelola kode akses pribadi siswa.
              </p>
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
              <div className="bg-white rounded-2xl border border-sky-100 p-5 space-y-4">
                <h2 className="font-bold text-slate-900 text-base">1. Tambah Kelas</h2>
                <form onSubmit={handleAddClass} className="flex gap-2">
                  <input
                    type="text"
                    value={newClassName}
                    onChange={(e) => setNewClassName(e.target.value)}
                    placeholder="Contoh: X A, XI B, XII A"
                    className="flex-1 px-3 py-2 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-sky-500"
                  />
                  <button
                    type="submit"
                    className="px-4 py-2 rounded-xl bg-sky-600 hover:bg-sky-700 text-white text-sm font-semibold cursor-pointer"
                  >
                    Tambah
                  </button>
                </form>

                <div className="space-y-1.5 pt-2">
                  <p className="text-xs font-semibold text-slate-500">Daftar Kelas Terdaftar:</p>
                  <div className="flex flex-wrap gap-2">
                    {classes.map((c) => (
                  <span
                    key={c.id}
                    className="inline-flex items-center gap-1.5 text-xs font-semibold px-3 py-1 rounded-full bg-sky-50 text-sky-800 border border-sky-200"
                  >
                    <span>
                      {c.name} ({students.filter((s) => s.classId === c.id).length})
                    </span>
                    <button
                      type="button"
                      onClick={() => handleDeleteClass(c.id, c.name)}
                      title={`Hapus kelas ${c.name}`}
                      className="text-sky-600 hover:text-red-600 font-bold leading-none cursor-pointer"
                    >
                      ×
                    </button>
                  </span>
                ))}
                    {classes.length === 0 && (
                      <span className="text-xs text-slate-400">Belum ada kelas.</span>
                    )}
                  </div>
                </div>
              </div>

              <div className="lg:col-span-2 bg-white rounded-2xl border border-sky-100 p-5 space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <h2 className="font-bold text-slate-900 text-base">
                    2. {studentForm.id ? 'Edit Data Siswa' : 'Tambah Siswa Baru / Impor Excel'}
                  </h2>
                  <label className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-50 text-emerald-800 border border-emerald-200 hover:bg-emerald-100 text-xs font-semibold cursor-pointer">
                    <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
                    Impor Excel (.xlsx/.csv)
                    <input
                      type="file"
                      accept=".xlsx,.xls,.csv"
                      onChange={handleExcelImport}
                      className="hidden"
                    />
                  </label>
                </div>

                <form onSubmit={handleSaveStudent} className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block text-xs font-semibold text-slate-600 mb-1">
                      Nama Lengkap Siswa *
                    </label>
                    <input
                      type="text"
                      required
                      value={studentForm.name}
                      onChange={(e) => setStudentForm((p) => ({ ...p, name: e.target.value }))}
                      placeholder="Nama lengkap siswa"
                      className="w-full px-3 py-2 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-sky-500"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-600 mb-1">
                      NIS / Identitas Siswa
                    </label>
                    <input
                      type="text"
                      value={studentForm.nis}
                      onChange={(e) => setStudentForm((p) => ({ ...p, nis: e.target.value }))}
                      placeholder="Contoh: 251001"
                      className="w-full px-3 py-2 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-sky-500"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-600 mb-1">
                      Kelas *
                    </label>
                    <select
                      required
                      value={studentForm.classId}
                      onChange={(e) => setStudentForm((p) => ({ ...p, classId: e.target.value }))}
                      className="w-full px-3 py-2 rounded-xl border border-slate-200 text-sm bg-white focus:outline-none focus:border-sky-500"
                    >
                      <option value="">Pilih Kelas</option>
                      {classes.map((c) => (
                        <option key={c.id} value={c.id}>
                          {c.name}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-600 mb-1">
                      Kode Akses Pribadi (Otomatis jika dikosongkan)
                    </label>
                    <div className="flex gap-2">
                      <input
                        type="text"
                        value={studentForm.accessCode}
                        onChange={(e) =>
                          setStudentForm((p) => ({ ...p, accessCode: e.target.value.toUpperCase() }))
                        }
                        placeholder="Otomatis"
                        className="flex-1 px-3 py-2 rounded-xl border border-slate-200 text-sm font-mono uppercase focus:outline-none focus:border-sky-500"
                      />
                      <button
                        type="button"
                        onClick={() => {
                          const cls = classes.find((c) => c.id === studentForm.classId);
                          setStudentForm((p) => ({
                            ...p,
                            accessCode: generateAccessCode(cls?.name, students.length + 1),
                          }));
                        }}
                        className="px-2.5 py-2 rounded-xl bg-sky-50 text-sky-700 border border-sky-200 text-xs font-semibold"
                        title="Buat Kode Otomatis"
                      >
                        Acak
                      </button>
                    </div>
                  </div>

                  <div className="sm:col-span-2 flex items-center gap-2 pt-1">
                    <button
                      type="submit"
                      className="px-5 py-2.5 rounded-xl bg-sky-600 hover:bg-sky-700 text-white text-sm font-semibold cursor-pointer"
                    >
                      {studentForm.id ? 'Simpan Perubahan Siswa' : 'Simpan Data Siswa'}
                    </button>
                    {studentForm.id && (
                      <button
                        type="button"
                        onClick={() =>
                          setStudentForm({
                            id: null,
                            name: '',
                            nis: '',
                            classId: classes[0]?.id || '',
                            accessCode: '',
                          })
                        }
                        className="px-4 py-2.5 rounded-xl bg-slate-100 text-slate-700 text-sm font-semibold"
                      >
                        Batal Edit
                      </button>
                    )}
                  </div>
                </form>

                <p className="text-[11px] text-slate-500">
                  Format kolom Excel yang didukung: <code className="bg-slate-100 px-1 rounded">Nama</code>,{' '}
                  <code className="bg-slate-100 px-1 rounded">NIS</code>,{' '}
                  <code className="bg-slate-100 px-1 rounded">Kelas</code>,{' '}
                  <code className="bg-slate-100 px-1 rounded">Kode Akses</code> (opsional).
                </p>
              </div>
            </div>

            <div className="bg-white rounded-2xl border border-sky-100 p-5 space-y-4">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                <h2 className="font-bold text-slate-900 text-base">
                  Daftar Siswa &amp; Kode Akses ({filteredStudents.length})
                </h2>

                <div className="flex flex-wrap items-center gap-2">
                  <select
                    value={selectedClassFilter}
                    onChange={(e) => setSelectedClassFilter(e.target.value)}
                    className="px-3 py-2 rounded-xl border border-slate-200 text-xs font-semibold bg-white"
                  >
                    <option value="ALL">Semua Kelas</option>
                    {classes.map((c) => (
                      <option key={c.id} value={c.id}>
                        Kelas {c.name}
                      </option>
                    ))}
                  </select>

                  <div className="relative">
                    <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                    <input
                      type="text"
                      value={studentSearch}
                      onChange={(e) => setStudentSearch(e.target.value)}
                      placeholder="Cari nama / NIS / kode..."
                      className="pl-9 pr-3 py-2 rounded-xl border border-slate-200 text-xs focus:outline-none focus:border-sky-500"
                    />
                  </div>
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-sm text-left">
                  <thead>
                    <tr className="border-b border-slate-200 text-xs text-slate-500 uppercase">
                      <th className="py-2.5 pr-3">No</th>
                      <th className="py-2.5 px-3">Nama Lengkap</th>
                      <th className="py-2.5 px-3">NIS</th>
                      <th className="py-2.5 px-3">Kelas</th>
                      <th className="py-2.5 px-3">Kode Akses Pribadi</th>
                      <th className="py-2.5 pl-3 text-right">Aksi</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredStudents.map((st, idx) => {
                      const cls = classes.find((c) => c.id === st.classId);
                      return (
                        <tr key={st.id} className="hover:bg-sky-50/40">
                          <td className="py-3 pr-3 text-slate-500">{idx + 1}</td>
                          <td className="py-3 px-3 font-semibold text-slate-900">{st.name}</td>
                          <td className="py-3 px-3 text-slate-600">{st.nis || '-'}</td>
                          <td className="py-3 px-3">
                            <span className="text-xs font-semibold px-2.5 py-0.5 rounded-full bg-sky-100 text-sky-800">
                              {cls?.name || '-'}
                            </span>
                          </td>
                          <td className="py-3 px-3">
                            <div className="inline-flex items-center gap-1.5">
                              <span className="font-mono text-xs font-semibold bg-slate-100 px-2.5 py-1 rounded-lg text-slate-800">
                                {st.accessCode}
                              </span>
                              <button
                                type="button"
                                onClick={() => {
                                  navigator.clipboard?.writeText(st.accessCode);
                                  setCopiedCodeId(st.id);
                                  setTimeout(() => setCopiedCodeId(null), 1800);
                                }}
                                className="p-1.5 rounded-lg hover:bg-sky-100 text-sky-700"
                                title="Salin Kode Akses"
                              >
                                {copiedCodeId === st.id ? (
                                  <Check className="w-3.5 h-3.5 text-emerald-600" />
                                ) : (
                                  <Copy className="w-3.5 h-3.5" />
                                )}
                              </button>
                            </div>
                          </td>
                          <td className="py-3 pl-3 text-right space-x-1.5">
                            <button
                              type="button"
                              onClick={() =>
                                setStudentForm({
                                  id: st.id,
                                  name: st.name,
                                  nis: st.nis || '',
                                  classId: st.classId,
                                  accessCode: st.accessCode,
                                })
                              }
                              className="p-1.5 rounded-lg hover:bg-sky-100 text-sky-700"
                              title="Edit"
                            >
                              <Edit3 className="w-4 h-4" />
                            </button>
                            <button
                              type="button"
                              onClick={() => handleDeleteStudent(st)}
                              className="p-1.5 rounded-lg hover:bg-rose-100 text-rose-600"
                              title="Hapus"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                    {filteredStudents.length === 0 && (
                      <tr>
                        <td colSpan={6} className="py-6 text-center text-slate-500 text-sm">
                          Tidak ada data siswa yang cocok.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {teacherTab === 'assessments' && (
          <div className="space-y-6">
            <div>
              <h1 className="text-2xl font-bold text-slate-900">
                Asesmen Sosiometri &amp; Bank Pertanyaan
              </h1>
              <p className="text-sm text-slate-500">
                Susun instrumen sosiometri, atur batas pilihan &amp; status, lalu bagikan tautan ke kelas sasaran.
              </p>
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
              <form
                onSubmit={handleSaveAssessment}
                className="lg:col-span-2 bg-white rounded-2xl border border-sky-100 p-5 sm:p-6 space-y-5"
              >
                <h2 className="font-bold text-slate-900 text-base">
                  {assessmentForm.id ? 'Edit Asesmen Sosiometri' : 'Buat Asesmen Sosiometri Baru'}
                </h2>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  <div className="sm:col-span-2">
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Judul Asesmen *
                    </label>
                    <input
                      type="text"
                      required
                      value={assessmentForm.title}
                      onChange={(e) => setAssessmentForm((p) => ({ ...p, title: e.target.value }))}
                      placeholder="Contoh: Pemetaan Pertemanan & Kerja Kelompok Kelas XI A"
                      className="w-full px-3.5 py-2.5 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-sky-500"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Kelas Sasaran *
                    </label>
                    <select
                      required
                      value={assessmentForm.classId}
                      onChange={(e) => setAssessmentForm((p) => ({ ...p, classId: e.target.value }))}
                      className="w-full px-3.5 py-2.5 rounded-xl border border-slate-200 text-sm bg-white focus:outline-none focus:border-sky-500"
                    >
                      <option value="">Pilih Kelas</option>
                      {classes.map((c) => (
                        <option key={c.id} value={c.id}>
                          {c.name}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Status Asesmen
                    </label>
                    <select
                      value={assessmentForm.status}
                      onChange={(e) => setAssessmentForm((p) => ({ ...p, status: e.target.value }))}
                      className="w-full px-3.5 py-2.5 rounded-xl border border-slate-200 text-sm bg-white focus:outline-none focus:border-sky-500"
                    >
                      <option value="draft">Draft</option>
                      <option value="aktif">Aktif</option>
                      <option value="selesai">Selesai</option>
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Tanggal Mulai
                    </label>
                    <input
                      type="date"
                      value={assessmentForm.startDate}
                      onChange={(e) =>
                        setAssessmentForm((p) => ({ ...p, startDate: e.target.value }))
                      }
                      className="w-full px-3.5 py-2.5 rounded-xl border border-slate-200 text-sm"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Batas Waktu Pengisian
                    </label>
                    <input
                      type="date"
                      value={assessmentForm.endDate}
                      onChange={(e) =>
                        setAssessmentForm((p) => ({ ...p, endDate: e.target.value }))
                      }
                      className="w-full px-3.5 py-2.5 rounded-xl border border-slate-200 text-sm"
                    />
                  </div>

                  <div className="sm:col-span-2">
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Deskripsi Asesmen
                    </label>
                    <textarea
                      rows={2}
                      value={assessmentForm.description}
                      onChange={(e) =>
                        setAssessmentForm((p) => ({ ...p, description: e.target.value }))
                      }
                      placeholder="Tujuan singkat pelaksanaan asesmen..."
                      className="w-full px-3.5 py-2 rounded-xl border border-slate-200 text-sm"
                    />
                  </div>

                  <div className="sm:col-span-2">
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Petunjuk Pengisian
                    </label>
                    <textarea
                      rows={2}
                      value={assessmentForm.instructions}
                      onChange={(e) =>
                        setAssessmentForm((p) => ({ ...p, instructions: e.target.value }))
                      }
                      className="w-full px-3.5 py-2 rounded-xl border border-slate-200 text-sm"
                    />
                  </div>
                </div>

                <div className="space-y-3 pt-2 border-t border-slate-100">
                  <p className="text-xs font-bold uppercase tracking-wider text-sky-700">
                    Pertanyaan Terpilih ({assessmentForm.questions.length})
                  </p>

                  {assessmentForm.questions.map((q, idx) => (
                    <div
                      key={q.id}
                      className="p-3.5 rounded-xl border border-slate-200 bg-slate-50/60 space-y-2.5"
                    >
                      <div className="flex items-start justify-between gap-2">
                        <p className="text-sm font-semibold text-slate-900">
                          {idx + 1}. [{q.aspect}] {q.text}
                        </p>
                        <button
                          type="button"
                          onClick={() => handleRemoveQuestionFromForm(q.id)}
                          className="p-1 text-rose-600 hover:bg-rose-100 rounded-lg"
                          title="Hapus Pertanyaan"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </div>

                      <div className="flex flex-wrap items-center gap-4 text-xs text-slate-700">
                        <label className="inline-flex items-center gap-1.5">
                          <span>Maks. pilihan:</span>
                          <input
                            type="number"
                            min={1}
                            max={10}
                            value={q.maxChoices}
                            onChange={(e) =>
                              handleUpdateQuestionInForm(q.id, {
                                maxChoices: Number(e.target.value) || 1,
                              })
                            }
                            className="w-16 px-2 py-1 rounded-lg border border-slate-300 bg-white"
                          />
                        </label>

                        <label className="inline-flex items-center gap-1.5 cursor-pointer">
                          <input
                            type="checkbox"
                            checked={Boolean(q.required)}
                            onChange={(e) =>
                              handleUpdateQuestionInForm(q.id, { required: e.target.checked })
                            }
                          />
                          <span>Wajib dijawab</span>
                        </label>
                      </div>
                    </div>
                  ))}
                </div>

                <div className="flex items-center gap-2 pt-2">
                  <button
                    type="submit"
                    className="px-6 py-2.5 rounded-xl bg-sky-600 hover:bg-sky-700 text-white text-sm font-semibold cursor-pointer"
                  >
                    {assessmentForm.id ? 'Simpan Perubahan Asesmen' : 'Simpan Asesmen'}
                  </button>
                  {assessmentForm.id && (
                    <button
                      type="button"
                      onClick={() =>
                        setAssessmentForm({
                          id: null,
                          title: '',
                          classId: classes[0]?.id || '',
                          description: '',
                          instructions:
                            'Pilihlah teman sekelas yang sesuai dengan setiap pernyataan di bawah ini secara jujur dan objektif.',
                          maxChoicesPerQuestion: 3,
                          startDate: formatDateInput(0),
                          endDate: formatDateInput(7),
                          status: 'aktif',
                          questions: [{ ...BANK_SOAL_SOSIOMETRI[0] }],
                        })
                      }
                      className="px-4 py-2.5 rounded-xl bg-slate-100 text-slate-700 text-sm font-semibold"
                    >
                      Batal Edit
                    </button>
                  )}
                </div>
              </form>

              <div className="bg-white rounded-2xl border border-sky-100 p-5 space-y-5 h-fit">
                <div>
                  <h2 className="font-bold text-slate-900 text-base">
                    Bank Contoh Pertanyaan Sosiometri
                  </h2>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Klik <strong>+ Pakai</strong> untuk menambahkan ke asesmen.
                  </p>
                </div>

                <div className="space-y-2.5 max-h-80 overflow-y-auto pr-1">
                  {BANK_SOAL_SOSIOMETRI.map((bq) => (
                    <div
                      key={bq.id}
                      className="p-3 rounded-xl border border-sky-100 bg-sky-50/40 space-y-1.5"
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-[11px] font-bold text-sky-700 uppercase">
                          Aspek {bq.aspect}
                        </span>
                        <button
                          type="button"
                          onClick={() => handleAddBankQuestionToForm(bq)}
                          className="text-xs font-semibold px-2.5 py-1 rounded-lg bg-white border border-sky-200 text-sky-700 hover:bg-sky-100 cursor-pointer"
                        >
                          + Pakai
                        </button>
                      </div>
                      <p className="text-xs text-slate-800 leading-relaxed">{bq.text}</p>
                    </div>
                  ))}
                </div>

                <div className="pt-4 border-t border-slate-100 space-y-3">
                  <h3 className="text-xs font-bold uppercase tracking-wider text-slate-700">
                    Buat Pertanyaan Sendiri
                  </h3>
                  <select
                    value={customQuestionAspect}
                    onChange={(e) => setCustomQuestionAspect(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs bg-white"
                  >
                    <option value="Pertemanan">Aspek Pertemanan</option>
                    <option value="Belajar">Aspek Belajar</option>
                    <option value="Kepercayaan">Aspek Kepercayaan</option>
                    <option value="Kerja Sama">Aspek Kerja Sama</option>
                    <option value="Lainnya">Aspek Lainnya</option>
                  </select>

                  <textarea
                    rows={2}
                    value={customQuestionText}
                    onChange={(e) => setCustomQuestionText(e.target.value)}
                    placeholder="Tulis pertanyaan sosiometri Anda..."
                    className="w-full px-3 py-2 rounded-xl border border-slate-200 text-xs"
                  />

                  <div className="flex items-center justify-between gap-2 text-xs">
                    <label className="flex items-center gap-1.5">
                      <span>Maks:</span>
                      <input
                        type="number"
                        min={1}
                        max={10}
                        value={customQuestionMax}
                        onChange={(e) => setCustomQuestionMax(Number(e.target.value) || 2)}
                        className="w-14 px-2 py-1 rounded-lg border border-slate-200"
                      />
                    </label>

                    <label className="flex items-center gap-1.5 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={customQuestionRequired}
                        onChange={(e) => setCustomQuestionRequired(e.target.checked)}
                      />
                      <span>Wajib</span>
                    </label>
                  </div>

                  <button
                    type="button"
                    onClick={handleAddCustomQuestion}
                    className="w-full py-2 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold cursor-pointer"
                  >
                    + Tambahkan ke Asesmen
                  </button>
                </div>
              </div>
            </div>

            <div className="bg-white rounded-2xl border border-sky-100 p-5 space-y-4">
              <h2 className="font-bold text-slate-900 text-base">
                Daftar Asesmen &amp; Pembagian Tautan
              </h2>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                {assessments.map((asm) => {
                  const cls = classes.find((c) => c.id === asm.classId);
                  const clsStudents = students.filter((s) => s.classId === asm.classId);
                  const asmResps = responses.filter((r) => r.assessmentId === asm.id);
                  const submittedIds = new Set(asmResps.map((r) => r.studentId));
                  const pendingStudents = clsStudents.filter((s) => !submittedIds.has(s.id));

                  return (
                    <div
                      key={asm.id}
                      className="p-4 rounded-2xl border border-slate-200 bg-slate-50/40 space-y-3"
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div>
                          <div className="flex items-center gap-2">
                            <span className="font-mono text-xs font-bold px-2 py-0.5 rounded bg-sky-100 text-sky-800">
                              {asm.code}
                            </span>
                            <span className="text-xs font-semibold text-slate-600">
                              Kelas {cls?.name || '-'}
                            </span>
                          </div>
                          <h3 className="font-bold text-slate-900 text-sm mt-1">{asm.title}</h3>
                        </div>

                        <span
                          className={`text-xs font-semibold px-2.5 py-0.5 rounded-full ${
                            asm.status === 'aktif'
                              ? 'bg-emerald-100 text-emerald-800'
                              : asm.status === 'selesai'
                              ? 'bg-slate-200 text-slate-700'
                              : 'bg-amber-100 text-amber-800'
                          }`}
                        >
                          {asm.status}
                        </span>
                      </div>

                      <div className="text-xs text-slate-600 flex flex-wrap gap-3">
                        <span>
                          Sudah mengisi: <strong>{submittedIds.size}</strong> / {clsStudents.length}
                        </span>
                        <span>
                          Belum mengisi:{' '}
                          <strong>
                            {pendingStudents.length > 0
                              ? pendingStudents.map((s) => s.name).join(', ')
                              : 'Semua sudah mengisi'}
                          </strong>
                        </span>
                      </div>

                      <div className="flex flex-wrap items-center gap-2 pt-1">
                        <button
                          type="button"
                          onClick={() => handleCopyShareLink(asm)}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-sky-600 hover:bg-sky-700 text-white text-xs font-semibold cursor-pointer"
                        >
                          <Share2 className="w-3.5 h-3.5" />
                          {copiedShareId === asm.id ? 'Tersalin!' : 'Salin Pesan WA & Tautan'}
                        </button>

                        {asm.status !== 'aktif' ? (
                          <button
                            type="button"
                            onClick={() => handleToggleAssessmentStatus(asm, 'aktif')}
                            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl bg-emerald-50 text-emerald-700 border border-emerald-200 text-xs font-semibold"
                          >
                            <Unlock className="w-3.5 h-3.5" />
                            Aktifkan
                          </button>
                        ) : (
                          <button
                            type="button"
                            onClick={() => handleToggleAssessmentStatus(asm, 'selesai')}
                            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl bg-amber-50 text-amber-800 border border-amber-200 text-xs font-semibold"
                          >
                            <Lock className="w-3.5 h-3.5" />
                            Tutup Asesmen
                          </button>
                        )}

                        <button
                          type="button"
                          onClick={() =>
                            setAssessmentForm({
                              ...asm,
                              questions: asm.questions || [],
                            })
                          }
                          className="p-1.5 rounded-lg bg-white border border-slate-200 text-slate-700 hover:bg-slate-100"
                          title="Edit Asesmen"
                        >
                          <Edit3 className="w-3.5 h-3.5" />
                        </button>

                        <button
                          type="button"
                          onClick={() => handleDeleteAssessment(asm)}
                          className="p-1.5 rounded-lg bg-white border border-rose-200 text-rose-600 hover:bg-rose-50"
                          title="Hapus Asesmen"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </div>
                  );
                })}
                {assessments.length === 0 && (
                  <p className="text-sm text-slate-500 py-4">
                    Belum ada asesmen tersimpan.
                  </p>
                )}
              </div>
            </div>
          </div>
        )}

        {teacherTab === 'results' && (
          <div className="space-y-6" ref={reportPrintRef}>
            <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4 print:hidden">
              <div>
                <h1 className="text-2xl font-bold text-slate-900">
                  Hasil Analisis &amp; Sosiogram Sosiometri
                </h1>
                <p className="text-sm text-slate-500">
                  Tabulasi otomatis, diagram jaringan sosiogram, interpretasi BK, dan ekspor laporan.
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={handleExportExcel}
                  disabled={!selectedAssessmentObj}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-semibold cursor-pointer"
                >
                  <FileSpreadsheet className="w-4 h-4" />
                  Unduh Excel
                </button>

                <button
                  type="button"
                  onClick={handlePrintOrPdf}
                  disabled={!selectedAssessmentObj}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-sky-600 hover:bg-sky-700 disabled:opacity-50 text-white text-xs font-semibold cursor-pointer"
                >
                  <FileText className="w-4 h-4" />
                  Unduh PDF / Cetak
                </button>
              </div>
            </div>

            <div className="bg-white rounded-2xl border border-sky-100 p-4 sm:p-5 grid grid-cols-1 md:grid-cols-3 gap-4 print:hidden">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">
                  Pilih Asesmen
                </label>
                <select
                  value={selectedResultAssessmentId}
                  onChange={(e) => {
                    setSelectedResultAssessmentId(e.target.value);
                    setSelectedQuestionFilter('ALL');
                  }}
                  className="w-full px-3 py-2 rounded-xl border border-slate-200 text-sm bg-white"
                >
                  {assessments.map((a) => {
                    const cls = classes.find((c) => c.id === a.classId);
                    return (
                      <option key={a.id} value={a.id}>
                        {a.title} ({cls?.name || '-'})
                      </option>
                    );
                  })}
                </select>
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">
                  Filter Berdasarkan Pertanyaan / Aspek
                </label>
                <select
                  value={selectedQuestionFilter}
                  onChange={(e) => setSelectedQuestionFilter(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-slate-200 text-sm bg-white"
                >
                  <option value="ALL">Seluruh Pertanyaan (Gabungan)</option>
                  {(selectedAssessmentObj?.questions || []).map((q, idx) => (
                    <option key={q.id} value={q.id}>
                      Soal {idx + 1} [{q.aspect}]: {q.text.slice(0, 45)}...
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">
                  Cari Nama Siswa di Tabulasi
                </label>
                <input
                  type="text"
                  value={resultStudentSearch}
                  onChange={(e) => setResultStudentSearch(e.target.value)}
                  placeholder="Ketik nama siswa..."
                  className="w-full px-3 py-2 rounded-xl border border-slate-200 text-sm"
                />
              </div>
            </div>

            {!selectedAssessmentObj ? (
              <div className="bg-white rounded-2xl border border-slate-200 p-8 text-center text-sm text-slate-500">
                Pilih atau buat asesmen terlebih dahulu untuk melihat hasil analisis sosiometri.
              </div>
            ) : (
              <>
                <div className="bg-white rounded-2xl border border-sky-100 p-5 flex flex-wrap items-center justify-between gap-4">
                  <div>
                    <span className="text-xs font-bold text-sky-700 uppercase">
                      Laporan Hasil Asesmen Sosiometri
                    </span>
                    <h2 className="text-lg font-bold text-slate-900">
                      {selectedAssessmentObj.title}
                    </h2>
                    <p className="text-xs text-slate-500">
                      Kelas:{' '}
                      <strong>
                        {classes.find((c) => c.id === selectedAssessmentObj.classId)?.name || '-'}
                      </strong>{' '}
                      • Kode: <span className="font-mono">{selectedAssessmentObj.code}</span> •
                      Status: <strong>{selectedAssessmentObj.status}</strong>
                    </p>
                  </div>
                  <div className="text-right text-xs text-slate-600">
                    <p>
                      Jumlah Siswa Kelas: <strong>{analysisData.classStudents.length}</strong>
                    </p>
                    <p>
                      Sudah Mengisi:{' '}
                      <strong className="text-emerald-700">
                        {analysisData.asmResponses.length}
                      </strong>{' '}
                      / {analysisData.classStudents.length} siswa
                    </p>
                  </div>
                </div>

                <div className="bg-white rounded-2xl border border-sky-100 p-5 sm:p-6 space-y-4">
                  <div className="flex items-center justify-between">
                    <h3 className="font-bold text-slate-900 text-base flex items-center gap-2">
                      <Network className="w-4 h-4 text-sky-600" />
                      Diagram Jaringan Sosiogram
                    </h3>
                  </div>
                  <SosiogramGraph
                    students={analysisData.classStudents}
                    responses={analysisData.asmResponses}
                    selectedQuestionId={selectedQuestionFilter}
                  />
                </div>

                <div className="bg-white rounded-2xl border border-sky-100 p-5 sm:p-6 space-y-4">
                  <h3 className="font-bold text-slate-900 text-base">
                    Tabulasi Sosiometri &amp; Status Pengisian Siswa
                  </h3>
                  <div className="overflow-x-auto">
                    <table className="w-full text-sm text-left">
                      <thead>
                        <tr className="border-b border-slate-200 text-xs text-slate-500 uppercase">
                          <th className="py-2.5 pr-3">No</th>
                          <th className="py-2.5 px-3">Nama Siswa</th>
                          <th className="py-2.5 px-3 text-center">Pilihan Diberikan</th>
                          <th className="py-2.5 px-3 text-center">Pilihan Diterima</th>
                          <th className="py-2.5 px-3">Teman yang Dipilih</th>
                          <th className="py-2.5 px-3">Pemilih Siswa Ini</th>
                          <th className="py-2.5 pl-3 text-right print:hidden">Akses</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {analysisData.rows
                          .filter((r) =>
                            !resultStudentSearch.trim()
                              ? true
                              : r.name.toLowerCase().includes(resultStudentSearch.trim().toLowerCase())
                          )
                          .map((r) => {
                            const hasSubmitted = analysisData.asmResponses.some(
                              (resp) => resp.studentId === r.id
                            );
                            return (
                              <tr key={r.id} className="hover:bg-sky-50/40">
                                <td className="py-3 pr-3 text-slate-500">{r.no}</td>
                                <td className="py-3 px-3 font-semibold text-slate-900">
                                  {r.name}
                                  {!hasSubmitted && (
                                    <span className="ml-2 text-[11px] font-medium px-2 py-0.5 rounded bg-amber-100 text-amber-800">
                                      Belum mengisi
                                    </span>
                                  )}
                                </td>
                                <td className="py-3 px-3 text-center font-semibold">{r.given}</td>
                                <td className="py-3 px-3 text-center">
                                  <span
                                    className={`font-bold px-2.5 py-0.5 rounded-full text-xs ${
                                      r.received === 0
                                        ? 'bg-amber-100 text-amber-800'
                                        : 'bg-sky-100 text-sky-800'
                                    }`}
                                  >
                                    {r.received}
                                  </span>
                                </td>
                                <td className="py-3 px-3 text-xs text-slate-700">
                                  {r.chosenNames.length > 0 ? r.chosenNames.join(', ') : '-'}
                                </td>
                                <td className="py-3 px-3 text-xs text-slate-700">
                                  {r.chooserNames.length > 0 ? r.chooserNames.join(', ') : '-'}
                                </td>
                                <td className="py-3 pl-3 text-right print:hidden">
                                  {hasSubmitted && (
                                    <button
                                      type="button"
                                      onClick={() =>
                                        handleReopenStudentAccess(
                                          selectedAssessmentObj.id,
                                          r.id,
                                          r.name
                                        )
                                      }
                                      className="text-xs font-semibold text-sky-700 hover:underline cursor-pointer"
                                      title="Buka kembali akses pengisian jika siswa perlu revisi"
                                    >
                                      Buka Ulang
                                    </button>
                                  )}
                                </td>
                              </tr>
                            );
                          })}
                      </tbody>
                    </table>
                  </div>
                </div>

                <div className="bg-white rounded-2xl border border-sky-100 p-5 sm:p-6 space-y-4">
                  <h3 className="font-bold text-slate-900 text-base">
                    Ringkasan Analisis Hubungan Sosial
                  </h3>

                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4 text-sm">
                    <div className="p-4 rounded-xl bg-sky-50/70 border border-sky-100 space-y-1">
                      <p className="font-bold text-sky-900 text-xs uppercase">
                        1. Siswa dengan Jumlah Pilihan Terbanyak
                      </p>
                      <p className="text-slate-700">
                        {analysisData.topChosen.length > 0
                          ? analysisData.topChosen
                              .map((x) => `${x.name} (${x.received} pilihan)`)
                              .join(', ')
                          : 'Belum ada data pilihan masuk.'}
                      </p>
                    </div>

                    <div className="p-4 rounded-xl bg-amber-50/70 border border-amber-200 space-y-1">
                      <p className="font-bold text-amber-900 text-xs uppercase">
                        2. Siswa yang Belum Memperoleh Pilihan (0 Pilihan)
                      </p>
                      <p className="text-slate-700">
                        {analysisData.zeroChosen.length > 0
                          ? analysisData.zeroChosen.map((x) => x.name).join(', ')
                          : 'Seluruh siswa sudah memperoleh minimal 1 pilihan.'}
                      </p>
                    </div>

                    <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-1">
                      <p className="font-bold text-slate-800 text-xs uppercase">
                        3. Pilihan Beberapa &amp; Sedikit
                      </p>
                      <p className="text-xs text-slate-700">
                        <strong>Beberapa pilihan (≥2):</strong>{' '}
                        {analysisData.midChosen.length > 0
                          ? analysisData.midChosen.map((x) => `${x.name} (${x.received})`).join(', ')
                          : '-'}
                      </p>
                      <p className="text-xs text-slate-700">
                        <strong>Sedikit pilihan (1):</strong>{' '}
                        {analysisData.lowChosen.length > 0
                          ? analysisData.lowChosen.map((x) => `${x.name} (${x.received})`).join(', ')
                          : '-'}
                      </p>
                    </div>

                    <div className="p-4 rounded-xl bg-emerald-50/60 border border-emerald-200 space-y-1">
                      <p className="font-bold text-emerald-900 text-xs uppercase">
                        4. Hubungan Timbal Balik &amp; Tidak Berbalas
                      </p>
                      <p className="text-xs text-slate-700">
                        <strong>Timbal balik (Mutual):</strong>{' '}
                        {analysisData.mutualPairs.length > 0
                          ? analysisData.mutualPairs.join('; ')
                          : 'Belum terdeteksi pasangan timbal balik.'}
                      </p>
                      <p className="text-xs text-slate-700">
                        <strong>Tidak berbalas:</strong>{' '}
                        {analysisData.unreciprocatedPairs.length > 0
                          ? analysisData.unreciprocatedPairs.slice(0, 8).join(', ') +
                            (analysisData.unreciprocatedPairs.length > 8 ? ' ...' : '')
                          : '-'}
                      </p>
                    </div>
                  </div>

                  <div className="p-4 rounded-xl bg-indigo-50/70 border border-indigo-200 text-xs text-indigo-950 leading-relaxed">
                    <strong>Catatan Profesional Bimbingan dan Konseling:</strong> Hasil sosiometri merupakan gambaran dinamika hubungan sosial siswa pada saat asesmen dilakukan dan tidak boleh dijadikan label negatif secara mutlak. Temuan ini perlu dikonfirmasi lebih lanjut melalui observasi kelas, wawancara individual, atau asesmen BK pendukung lainnya.
                  </div>
                </div>
              </>
            )}
          </div>
        )}

        {teacherTab === 'account' && (
          <div className="bg-white rounded-2xl border border-sky-100 p-6 space-y-4 max-w-2xl">
            <h1 className="text-xl font-bold text-slate-900">Akun Guru BK &amp; Keamanan Data</h1>
            <div className="space-y-2 text-sm text-slate-700">
              <p>
                <strong>Email Akun Aktif:</strong> {authUser?.email || 'Sesi Sementara'}
              </p>
              <p>
                <strong>Penyimpanan Data:</strong> Cloud Database (Firebase Firestore) sehingga data tersimpan lintas perangkat dan sesi browser.
              </p>
            </div>
            <div className="p-4 rounded-xl bg-sky-50 border border-sky-100 text-xs text-slate-700 space-y-1.5">
              <p className="font-bold text-sky-900">Pengaturan Produksi Sekolah:</p>
              <p>1. Ganti nilai <code className="bg-white px-1 rounded">firebaseConfig</code> pada <code className="bg-white px-1 rounded">src/App.jsx</code> dengan proyek Firebase milik sekolah Anda.</p>
              <p>2. Aktifkan <strong>Anonymous</strong> dan <strong>Email/Password</strong> di menu Firebase Authentication.</p>
              <p>3. Tambahkan domain hosting Vercel Anda ke <strong>Authorized domains</strong> di Firebase Authentication.</p>
            </div>
          </div>
        )}
      </main>
    </div>
  );
}