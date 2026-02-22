import { useState, useCallback } from 'react';
import {
  Link2, Loader2, Plus, Trash2, FileDown, 
  CheckCircle2, AlertCircle, BookOpen, Settings2,
} from 'lucide-react';
import * as api from './api';
import { normalizeType, generateAndDownload } from './wordExport';
import type { MatrixItem, ExamInfo, FilterOptions } from './types';

// ============================================================================
// HELPERS
// ============================================================================
const SECTION_ORDER = ['Trắc nghiệm', 'Đúng sai', 'Trả lời ngắn', 'Tự luận'];

function typeColor(type: string) {
  const t = (type || '').toLowerCase();
  if (t.includes('trắc nghiệm')) return 'bg-teal-100 text-teal-800';
  if (t.includes('đúng sai')) return 'bg-amber-100 text-amber-800';
  if (t.includes('trả lời ngắn')) return 'bg-emerald-100 text-emerald-800';
  if (t.includes('tự luận')) return 'bg-rose-100 text-rose-800';
  return 'bg-gray-100 text-gray-800';
}

// ============================================================================
// APP
// ============================================================================
export default function App() {
  // Connection
  const [gasUrl, setGasUrl] = useState(() => localStorage.getItem('gasUrl') || '');
  const [connected, setConnected] = useState(false);
  const [loading, setLoading] = useState(false);

  // Status
  const [status, setStatus] = useState<{ type: 'success' | 'error' | 'info'; text: string } | null>(null);

  // Data
  const [grades, setGrades] = useState<string[]>([]);
  const [selectedGrade, setSelectedGrade] = useState('');
  const [topics, setTopics] = useState<string[]>([]);
  const [filterOpts, setFilterOpts] = useState<FilterOptions>({ types: [], levels: [], counts: {} });

  // Matrix builder
  const [selTopic, setSelTopic] = useState('');
  const [selType, setSelType] = useState('');
  const [selLevel, setSelLevel] = useState('');
  const [selCount, setSelCount] = useState(1);
  const [matrix, setMatrix] = useState<MatrixItem[]>([]);

  // Exam info
  const [examInfo, setExamInfo] = useState<ExamInfo>({
    schoolName: 'TRƯỜNG THCS-THPT ...',
    department: 'Tổ Toán',
    subject: 'TOÁN',
    examType: 'GIỮA KỲ I',
    duration: '45',
    grade: '',
  });

  const [generating, setGenerating] = useState(false);
  const [genStatus, setGenStatus] = useState('');

  // ---- Connect ----
  const handleConnect = useCallback(async () => {
    if (!gasUrl.trim()) return;
    setLoading(true);
    setStatus(null);
    try {
      await api.ping(gasUrl.trim());
      localStorage.setItem('gasUrl', gasUrl.trim());
      const g = await api.getGrades(gasUrl.trim());
      setGrades(g || []);
      setConnected(true);
      setStatus({ type: 'success', text: 'Kết nối thành công!' });
    } catch (e: any) {
      setStatus({ type: 'error', text: 'Lỗi: ' + e.message });
    }
    setLoading(false);
  }, [gasUrl]);

  // ---- Grade change ----
  const handleGradeChange = useCallback(async (grade: string) => {
    setSelectedGrade(grade);
    setTopics([]);
    setSelTopic('');
    setFilterOpts({ types: [], levels: [], counts: {} });
    setExamInfo(p => ({ ...p, grade }));
    if (!grade) return;
    try {
      const t = await api.getTopics(gasUrl, grade);
      setTopics(t || []);
    } catch (e: any) {
      setStatus({ type: 'error', text: e.message });
    }
  }, [gasUrl]);

  // ---- Topic change ----
  const handleTopicChange = useCallback(async (topic: string) => {
    setSelTopic(topic);
    setSelType('');
    setSelLevel('');
    setFilterOpts({ types: [], levels: [], counts: {} });
    if (!topic) return;
    try {
      const fo = await api.getFilterOptions(gasUrl, selectedGrade, topic);
      setFilterOpts(fo || { types: [], levels: [], counts: {} });
      if (fo.types?.length) setSelType(fo.types[0]);
      if (fo.levels?.length) setSelLevel(fo.levels[0]);
    } catch (e: any) {
      setStatus({ type: 'error', text: e.message });
    }
  }, [gasUrl, selectedGrade]);

  const availableCount = selType && selLevel ? (filterOpts.counts[`${selType}|||${selLevel}`] || 0) : 0;

  // ---- Add to matrix ----
  const handleAdd = () => {
    if (!selTopic || !selType || !selLevel || selCount < 1) return;
    const exists = matrix.find(m => m.topic === selTopic && m.question_type === selType && m.level === selLevel);
    if (exists) {
      setStatus({ type: 'error', text: 'Đã có trong ma trận! Xóa trước khi thêm lại.' });
      return;
    }
    setMatrix(prev => [...prev, {
      id: Date.now(),
      grade: selectedGrade,
      topic: selTopic,
      question_type: selType,
      level: selLevel,
      count: Number(selCount),
    }]);
    setStatus({ type: 'success', text: 'Đã thêm vào ma trận!' });
  };

  const handleRemove = (id: number) => setMatrix(prev => prev.filter(m => m.id !== id));

  // ---- Generate ----
  const handleGenerate = async () => {
    if (matrix.length === 0) {
      setStatus({ type: 'error', text: 'Ma trận đề trống!' });
      return;
    }
    setGenerating(true);
    setGenStatus('Đang lấy câu hỏi...');
    try {
      const result = await api.getQuestionsForExam(gasUrl, matrix);
      const questions = result.questions || [];
      const errors = result.errors || [];

      if (questions.length === 0) throw new Error('Không tìm được câu hỏi nào!');

      // Fetch images
      const imageIds = questions.map(q => q.image_id).filter(Boolean);
      let imageDataMap = {};
      if (imageIds.length > 0) {
        setGenStatus(`Đang tải ${imageIds.length} hình ảnh...`);
        try {
          imageDataMap = await api.getImagesBase64(gasUrl, imageIds);
        } catch { /* skip */ }
      }

      // Sort by section order
      const sorted = [...questions].sort((a, b) => {
        const ia = SECTION_ORDER.indexOf(normalizeType(a.question_type));
        const ib = SECTION_ORDER.indexOf(normalizeType(b.question_type));
        return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
      });

      // Generate Word
      const fileName = await generateAndDownload(examInfo, sorted, imageDataMap, setGenStatus);
      let msg = `Tạo đề thành công! (${questions.length} câu) → ${fileName}`;
      if (errors.length) msg += ' | Lưu ý: ' + errors.join('; ');
      setStatus({ type: 'success', text: msg });
    } catch (e: any) {
      setStatus({ type: 'error', text: e.message });
    }
    setGenStatus('');
    setGenerating(false);
  };

  // ---- Summaries ----
  const totalQ = matrix.reduce((s, m) => s + m.count, 0);
  const typeSummary: Record<string, number> = {};
  matrix.forEach(m => {
    const n = normalizeType(m.question_type);
    typeSummary[n] = (typeSummary[n] || 0) + m.count;
  });

  // ============================================================================
  // RENDER
  // ============================================================================
  return (
    <div className="min-h-screen bg-gradient-to-br from-teal-50 to-slate-50">
      <div className="max-w-4xl mx-auto px-4 py-6">

        {/* Header */}
        <div className="text-center mb-6">
          <h1 className="text-2xl font-bold text-slate-800 flex items-center justify-center gap-2">
            <BookOpen className="w-7 h-7 text-teal-600" /> Tạo Đề Kiểm Tra
          </h1>
          <p className="text-slate-500 text-sm mt-1">Chọn khối → Chủ đề → Loại câu hỏi → Xuất Word</p>
        </div>

        {/* Status */}
        {status && (
          <div className={`mb-4 p-3 rounded-lg text-sm flex items-start gap-2 ${
            status.type === 'success' ? 'bg-emerald-50 text-emerald-800 border border-emerald-200' :
            status.type === 'error' ? 'bg-red-50 text-red-800 border border-red-200' :
            'bg-teal-50 text-teal-800 border border-teal-200'
          }`}>
            {status.type === 'success' ? <CheckCircle2 className="w-4 h-4 mt-0.5 shrink-0" /> :
              <AlertCircle className="w-4 h-4 mt-0.5 shrink-0" />}
            <span>{status.text}</span>
          </div>
        )}

        {/* STEP 0: Connect */}
        {!connected && (
          <Card title="Kết nối" step={0} icon={<Link2 className="w-4 h-4" />}>
            <div className="flex gap-2">
              <input
                className="flex-1 px-3 py-2 border border-slate-200 rounded-lg text-sm focus:outline-none focus:ring-2 focus:ring-teal-500"
                placeholder="Dán URL Google Apps Script Web App..."
                value={gasUrl}
                onChange={e => setGasUrl(e.target.value)}
                onKeyDown={e => e.key === 'Enter' && handleConnect()}
              />
              <button onClick={handleConnect} disabled={loading || !gasUrl.trim()}
                className="px-5 py-2 bg-teal-600 text-white rounded-lg text-sm font-semibold hover:bg-teal-700 disabled:bg-slate-300 disabled:cursor-not-allowed flex items-center gap-2 transition-colors">
                {loading ? <Loader2 className="w-4 h-4 animate-spin" /> : null}
                {loading ? 'Kết nối...' : 'Kết nối'}
              </button>
            </div>
          </Card>
        )}

        {connected && (
          <>
            {/* STEP 1: Grade */}
            <Card title="Chọn Khối" step={1}>
              <div className="flex gap-2 flex-wrap">
                {grades.map(g => (
                  <button key={g} onClick={() => handleGradeChange(g)}
                    className={`px-4 py-2 rounded-lg text-sm font-semibold transition-all ${
                      selectedGrade === g
                        ? 'bg-teal-600 text-white shadow-md'
                        : 'bg-white border border-slate-200 text-slate-700 hover:border-teal-400 hover:text-teal-700'
                    }`}>
                    Khối {g}
                  </button>
                ))}
              </div>
            </Card>

            {/* STEP 2: Matrix */}
            {selectedGrade && (
              <Card title="Thêm vào Ma trận đề" step={2}>
                <div className="grid grid-cols-2 sm:grid-cols-5 gap-3 items-end">
                  {/* Topic */}
                  <div className="col-span-2 sm:col-span-1">
                    <Label>Chủ đề</Label>
                    <Select value={selTopic} onChange={e => handleTopicChange(e.target.value)}>
                      <option value="">-- Chọn --</option>
                      {topics.map(t => <option key={t} value={t}>{t}</option>)}
                    </Select>
                  </div>
                  {/* Type */}
                  <div>
                    <Label>Loại câu hỏi</Label>
                    <Select value={selType} onChange={e => setSelType(e.target.value)} disabled={!selTopic}>
                      <option value="">-- Chọn --</option>
                      {filterOpts.types.map(t => <option key={t} value={t}>{t}</option>)}
                    </Select>
                  </div>
                  {/* Level */}
                  <div>
                    <Label>Mức độ</Label>
                    <Select value={selLevel} onChange={e => setSelLevel(e.target.value)} disabled={!selTopic}>
                      <option value="">-- Chọn --</option>
                      {filterOpts.levels.map(l => <option key={l} value={l}>{l}</option>)}
                    </Select>
                  </div>
                  {/* Count */}
                  <div>
                    <Label>
                      Số câu
                      {availableCount > 0 && <span className="ml-1 text-xs bg-teal-50 text-teal-600 px-1.5 py-0.5 rounded font-normal">
                        /{availableCount}
                      </span>}
                    </Label>
                    <input type="number" min={1} max={availableCount || 99} value={selCount}
                      onChange={e => setSelCount(Number(e.target.value))}
                      disabled={!selType || !selLevel}
                      className="w-full px-3 py-2 border border-slate-200 rounded-lg text-sm focus:outline-none focus:ring-2 focus:ring-teal-500 disabled:bg-slate-50"
                    />
                  </div>
                  {/* Add button */}
                  <div>
                    <button onClick={handleAdd}
                      disabled={!selTopic || !selType || !selLevel || selCount < 1}
                      className="w-full px-4 py-2 bg-teal-600 text-white rounded-lg text-sm font-semibold hover:bg-teal-700 disabled:bg-slate-300 disabled:cursor-not-allowed flex items-center justify-center gap-1 transition-colors">
                      <Plus className="w-4 h-4" /> Thêm
                    </button>
                  </div>
                </div>

                {/* Matrix Table */}
                {matrix.length > 0 && (
                  <div className="mt-4">
                    <div className="overflow-x-auto rounded-lg border border-slate-200">
                      <table className="w-full text-sm">
                        <thead>
                          <tr className="bg-teal-50">
                            <th className="text-left px-3 py-2.5 font-semibold text-teal-800">#</th>
                            <th className="text-left px-3 py-2.5 font-semibold text-teal-800">Chủ đề</th>
                            <th className="text-left px-3 py-2.5 font-semibold text-teal-800">Loại</th>
                            <th className="text-left px-3 py-2.5 font-semibold text-teal-800">Mức độ</th>
                            <th className="text-center px-3 py-2.5 font-semibold text-teal-800">Số câu</th>
                            <th className="px-3 py-2.5"></th>
                          </tr>
                        </thead>
                        <tbody>
                          {matrix.map((m, idx) => (
                            <tr key={m.id} className="border-t border-slate-100 hover:bg-teal-50/30 transition-colors">
                              <td className="px-3 py-2.5 text-slate-500">{idx + 1}</td>
                              <td className="px-3 py-2.5 font-medium">{m.topic}</td>
                              <td className="px-3 py-2.5">
                                <span className={`inline-block px-2 py-0.5 rounded text-xs font-semibold ${typeColor(m.question_type)}`}>
                                  {m.question_type}
                                </span>
                              </td>
                              <td className="px-3 py-2.5 text-slate-600">{m.level}</td>
                              <td className="px-3 py-2.5 text-center font-bold text-teal-700">{m.count}</td>
                              <td className="px-3 py-2.5">
                                <button onClick={() => handleRemove(m.id)}
                                  className="p-1 text-red-400 hover:text-red-600 hover:bg-red-50 rounded transition-colors">
                                  <Trash2 className="w-4 h-4" />
                                </button>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>

                    {/* Summary */}
                    <div className="flex gap-3 mt-4 flex-wrap">
                      <SummaryBadge num={totalQ} label="Tổng câu" highlight />
                      {Object.entries(typeSummary).map(([type, count]) => (
                        <SummaryBadge key={type} num={count} label={type} />
                      ))}
                    </div>
                  </div>
                )}
              </Card>
            )}

            {/* STEP 3: Exam Info & Export */}
            {matrix.length > 0 && (
              <Card title="Thông tin đề & Xuất file" step={3} icon={<Settings2 className="w-4 h-4" />}>
                <div className="grid grid-cols-2 sm:grid-cols-3 gap-3 mb-5">
                  <Field label="Trường" value={examInfo.schoolName} onChange={v => setExamInfo(p => ({ ...p, schoolName: v }))} />
                  <Field label="Tổ / Nhóm" value={examInfo.department} onChange={v => setExamInfo(p => ({ ...p, department: v }))} />
                  <Field label="Môn" value={examInfo.subject} onChange={v => setExamInfo(p => ({ ...p, subject: v }))} />
                  <Field label="Loại đề" value={examInfo.examType} onChange={v => setExamInfo(p => ({ ...p, examType: v }))} placeholder="Giữa kỳ I, Cuối kỳ II..." />
                  <Field label="Thời gian (phút)" value={examInfo.duration} onChange={v => setExamInfo(p => ({ ...p, duration: v }))} type="number" />
                  <Field label="Khối" value={examInfo.grade} disabled />
                </div>

                <div className="text-center">
                  <button onClick={handleGenerate} disabled={generating}
                    className="px-8 py-3 bg-teal-600 text-white rounded-xl font-bold text-base hover:bg-teal-700 disabled:bg-slate-300 disabled:cursor-not-allowed flex items-center justify-center gap-2 mx-auto shadow-lg hover:shadow-xl transition-all">
                    {generating ? (
                      <><Loader2 className="w-5 h-5 animate-spin" /> {genStatus}</>
                    ) : (
                      <><FileDown className="w-5 h-5" /> Xuất Đề Word + Đáp Án</>
                    )}
                  </button>
                </div>
              </Card>
            )}

            {/* Disconnect */}
            <div className="text-center py-3">
              <button onClick={() => { setConnected(false); setMatrix([]); setSelectedGrade(''); }}
                className="text-sm text-slate-400 hover:text-teal-600 transition-colors">
                Đổi URL kết nối
              </button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

// ============================================================================
// SUB-COMPONENTS
// ============================================================================
function Card({ title, step, icon, children }: {
  title: string; step: number; icon?: React.ReactNode; children: React.ReactNode;
}) {
  return (
    <div className="bg-white rounded-xl p-5 mb-4 shadow-sm border border-slate-100">
      <h2 className="text-base font-bold text-slate-700 mb-4 flex items-center gap-2">
        <span className="w-7 h-7 bg-teal-600 text-white rounded-full flex items-center justify-center text-xs font-bold">{step}</span>
        {icon}
        {title}
      </h2>
      {children}
    </div>
  );
}

function Label({ children }: { children: React.ReactNode }) {
  return <label className="block text-xs font-semibold text-slate-500 mb-1">{children}</label>;
}

function Select(props: React.SelectHTMLAttributes<HTMLSelectElement>) {
  return (
    <select {...props}
      className="w-full px-3 py-2 border border-slate-200 rounded-lg text-sm focus:outline-none focus:ring-2 focus:ring-teal-500 disabled:bg-slate-50 bg-white"
    />
  );
}

function Field({ label, value, onChange, disabled, type = 'text', placeholder }: {
  label: string; value: string; onChange?: (v: string) => void; disabled?: boolean; type?: string; placeholder?: string;
}) {
  return (
    <div>
      <Label>{label}</Label>
      <input type={type} value={value} placeholder={placeholder} disabled={disabled}
        onChange={e => onChange?.(e.target.value)}
        className="w-full px-3 py-2 border border-slate-200 rounded-lg text-sm focus:outline-none focus:ring-2 focus:ring-teal-500 disabled:bg-slate-100"
      />
    </div>
  );
}

function SummaryBadge({ num, label, highlight }: { num: number; label: string; highlight?: boolean }) {
  return (
    <div className={`rounded-lg px-4 py-2 text-center flex-1 min-w-[100px] ${highlight ? 'bg-teal-50 border border-teal-200' : 'bg-slate-50'}`}>
      <div className={`text-xl font-bold ${highlight ? 'text-teal-700' : 'text-slate-700'}`}>{num}</div>
      <div className="text-xs text-slate-500">{label}</div>
    </div>
  );
}
