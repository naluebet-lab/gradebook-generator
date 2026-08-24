import { useMemo, useState } from 'react';
import { defaultConfig } from './lib/types';
import type { GeneratorConfig } from './lib/types';
import SectionsEditor from './components/SectionsEditor';
import GradeBandsEditor from './components/GradeBandsEditor';
import RosterUploader from './components/RosterUploader';
import { downloadXlsx } from './lib/download';

function Field({
  label,
  value,
  onChange,
  placeholder,
  type = 'text',
}: {
  label: string;
  value: string | number;
  onChange: (v: string) => void;
  placeholder?: string;
  type?: string;
}) {
  return (
    <div className="field">
      <label>{label}</label>
      <input type={type} value={value} placeholder={placeholder} onChange={(e) => onChange(e.target.value)} />
    </div>
  );
}

export default function App() {
  const [config, setConfig] = useState<GeneratorConfig>(defaultConfig);
  const [generating, setGenerating] = useState(false);
  const [genWarnings, setGenWarnings] = useState<string[]>([]);
  const [genError, setGenError] = useState<string | null>(null);
  const [lastFileName, setLastFileName] = useState<string | null>(null);

  const totalStudents = useMemo(() => config.rooms.reduce((s, r) => s + r.students.length, 0), [config.rooms]);
  const scoreSum = useMemo(
    () => config.sections.reduce((s, sec) => s + (Number(sec.fullScore) || 0), 0),
    [config.sections]
  );

  function updateSubject<K extends keyof GeneratorConfig['subject']>(key: K, value: GeneratorConfig['subject'][K]) {
    setConfig((c) => ({ ...c, subject: { ...c.subject, [key]: value } }));
  }

  async function handleGenerate() {
    setGenerating(true);
    setGenError(null);
    setGenWarnings([]);
    try {
      const { buildWorkbook } = await import('./lib/workbook');
      const result = await buildWorkbook(config);
      setGenWarnings(result.warnings);
      downloadXlsx(result.buffer, result.fileName);
      setLastFileName(result.fileName);
    } catch (e) {
      setGenError((e as Error).message || 'สร้างไฟล์ไม่สำเร็จ');
    } finally {
      setGenerating(false);
    }
  }

  const canGenerate = config.rooms.length > 0 && config.rooms.some((r) => r.students.length > 0);

  return (
    <div>
      <header className="app-header">
        <h1>เว็บสร้างไฟล์รวมคะแนน–ตัดเกรด</h1>
        <p>
          กรอกข้อมูลรายวิชา หมวดคะแนน และอัปโหลดรายชื่อนักเรียนแต่ละห้อง ระบบจะสร้างไฟล์ Excel
          พร้อมสูตรคำนวณและตัดเกรดอัตโนมัติให้ทันที — ข้อมูลทั้งหมดประมวลผลในเบราว์เซอร์ของคุณ ไม่ถูกส่งขึ้นเซิร์ฟเวอร์ใด ๆ
        </p>
      </header>

      <section className="card">
        <h2>
          <span className="step-badge">1</span>ข้อมูลรายวิชา
        </h2>
        <p className="card-desc">ข้อมูลนี้จะไปแสดงในทุกชีตของไฟล์ที่สร้าง แก้ไขภายหลังได้ที่ชีต "ตั้งค่ารายวิชา"</p>
        <div className="field-grid">
          <Field label="รหัสวิชา" value={config.subject.subjectCode} onChange={(v) => updateSubject('subjectCode', v)} />
          <Field label="ชื่อวิชา" value={config.subject.subjectName} onChange={(v) => updateSubject('subjectName', v)} />
          <Field label="ครูผู้สอน" value={config.subject.teacherName} onChange={(v) => updateSubject('teacherName', v)} />
          <Field label="ระดับชั้น" value={config.subject.level} onChange={(v) => updateSubject('level', v)} placeholder="เช่น ปวช.2" />
          <Field label="ภาคเรียนที่" value={config.subject.semester} onChange={(v) => updateSubject('semester', v)} />
          <Field label="ปีการศึกษา" value={config.subject.academicYear} onChange={(v) => updateSubject('academicYear', v)} />
        </div>
      </section>

      <section className="card">
        <h2>
          <span className="step-badge">2</span>หมวดคะแนน
        </h2>
        <p className="card-desc">กำหนดหมวดคะแนนและคะแนนเต็มของแต่ละหมวด ผลรวมต้องเท่ากับ 100</p>
        <SectionsEditor sections={config.sections} onChange={(sections) => setConfig((c) => ({ ...c, sections }))} />
      </section>

      <section className="card">
        <h2>
          <span className="step-badge">3</span>การขาดเรียน / ขร.
        </h2>
        <p className="card-desc">ใช้คำนวณคะแนนหักในหมวดพฤติกรรม และตัดสินผลการเรียน "ขร." อัตโนมัติ</p>
        <div className="field-grid">
          <Field
            label="คะแนนหักต่อการขาดเรียน (ครั้งละ)"
            type="number"
            value={config.absencePenalty}
            onChange={(v) => setConfig((c) => ({ ...c, absencePenalty: Number(v) }))}
          />
          <Field
            label="ขาดเรียนตั้งแต่กี่ครั้งขึ้นไปติด ขร."
            type="number"
            value={config.absenceThreshold}
            onChange={(v) => setConfig((c) => ({ ...c, absenceThreshold: Number(v) }))}
          />
        </div>
      </section>

      <section className="card">
        <h2>
          <span className="step-badge">4</span>เกณฑ์ตัดเกรด
        </h2>
        <p className="card-desc">ค่าเริ่มต้นอิงเกณฑ์มาตรฐานอาชีวศึกษา แก้ไขได้ตามต้องการ</p>
        <GradeBandsEditor bands={config.gradeBands} onChange={(gradeBands) => setConfig((c) => ({ ...c, gradeBands }))} />
      </section>

      <section className="card">
        <h2>
          <span className="step-badge">5</span>รายชื่อนักเรียนแต่ละห้อง
        </h2>
        <p className="card-desc">
          อัปโหลดไฟล์รายชื่อ 1 ไฟล์ต่อ 1 ห้อง รองรับ .csv, .xlsx, .xls, .pdf (คอลัมน์/ลำดับ: เลขที่, เลขประจำตัว, ชื่อ-สกุล)
          ไฟล์ CSV จากระบบ ศธ.02 มักเป็น encoding แบบ TIS-620 — ระบบตรวจจับให้อัตโนมัติ ส่วนไฟล์ PDF ต้องเป็นไฟล์ดิจิทัลที่คัดลอกข้อความได้
          (ไม่ใช่ไฟล์สแกน) และควรตรวจสอบชื่อ-นามสกุลที่อ่านได้อีกครั้งก่อนใช้งานจริง
        </p>
        <RosterUploader rooms={config.rooms} onChange={(rooms) => setConfig((c) => ({ ...c, rooms }))} />
      </section>

      {genError && <div className="error-box">{genError}</div>}
      {genWarnings.length > 0 && (
        <div className="warning-box">
          <strong>สร้างไฟล์สำเร็จ แต่มีข้อควรตรวจสอบ:</strong>
          <ul>
            {genWarnings.map((w, i) => (
              <li key={i}>{w}</li>
            ))}
          </ul>
        </div>
      )}
      {lastFileName && !genError && genWarnings.length === 0 && (
        <div className="warning-box" style={{ background: '#dcfce7', borderColor: '#86efac', color: '#15803d' }}>
          ดาวน์โหลดไฟล์ "{lastFileName}" แล้ว — เปิดด้วย Excel หรือ LibreOffice เพื่อกรอกชื่องาน/คะแนนดิบต่อได้ทันที
        </div>
      )}

      <div className="generate-bar">
        <div className="inner">
          <span className="sum-check">
            {totalStudents} คน / {config.rooms.length} ห้อง ·{' '}
            <span style={{ color: scoreSum === 100 ? '#15803d' : '#b45309' }}>รวมคะแนนเต็ม {scoreSum}/100</span>
          </span>
          <button className="btn-primary" disabled={!canGenerate || generating} onClick={handleGenerate}>
            {generating ? 'กำลังสร้างไฟล์…' : 'สร้างไฟล์ Excel'}
          </button>
        </div>
      </div>

      <p className="footer-note">
        ไฟล์ที่ได้ใช้สูตร Excel มาตรฐาน (ไม่ใช้ XLOOKUP/FILTER) เปิดได้ทั้ง Microsoft Excel และ LibreOffice · เว็บนี้ทำงานฝั่งเบราว์เซอร์ล้วน
        สามารถแชร์ลิงก์ให้ครูท่านอื่นใช้งานได้โดยไม่ต้องติดตั้งอะไรเพิ่ม
      </p>
    </div>
  );
}
