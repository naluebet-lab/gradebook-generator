import { useRef, useState } from 'react';
import type { RoomRoster } from '../lib/types';
import { decodeRosterFile, parseRosterCsv, type RosterEncoding } from '../lib/csv';

interface Props {
  rooms: RoomRoster[];
  onChange: (rooms: RoomRoster[]) => void;
}

export default function RosterUploader({ rooms, onChange }: Props) {
  const [dragOver, setDragOver] = useState(false);
  const [encoding, setEncoding] = useState<RosterEncoding | 'auto'>('auto');
  const [busy, setBusy] = useState(false);
  const [fileWarnings, setFileWarnings] = useState<string[]>([]);
  const inputRef = useRef<HTMLInputElement>(null);

  async function handleFiles(files: FileList | File[]) {
    setBusy(true);
    const warnings: string[] = [];
    const newRooms: RoomRoster[] = [];
    for (const file of Array.from(files)) {
      const name = file.name.toLowerCase();
      try {
        if (name.endsWith('.csv')) {
          const text = await decodeRosterFile(file, encoding === 'auto' ? undefined : encoding);
          const { roster, warnings: w } = parseRosterCsv(text, file.name);
          newRooms.push(roster);
          warnings.push(...w);
        } else if (name.endsWith('.xlsx') || name.endsWith('.xls')) {
          const { parseRosterXlsx } = await import('../lib/xlsxRoster');
          const { roster, warnings: w } = await parseRosterXlsx(file);
          newRooms.push(roster);
          warnings.push(...w);
        } else if (name.endsWith('.pdf')) {
          const { parseRosterPdf } = await import('../lib/pdfRoster');
          const { roster, warnings: w } = await parseRosterPdf(file);
          newRooms.push(roster);
          warnings.push(...w);
        } else {
          warnings.push(`ข้าม "${file.name}" — รองรับเฉพาะไฟล์ .csv, .xlsx, .xls, .pdf`);
        }
      } catch (e) {
        warnings.push(`อ่านไฟล์ "${file.name}" ไม่สำเร็จ: ${(e as Error).message}`);
      }
    }
    onChange([...rooms, ...newRooms]);
    setFileWarnings(warnings);
    setBusy(false);
  }

  function onDrop(e: React.DragEvent) {
    e.preventDefault();
    setDragOver(false);
    if (e.dataTransfer.files.length) void handleFiles(e.dataTransfer.files);
  }

  function updateRoom(id: string, patch: Partial<RoomRoster>) {
    onChange(rooms.map((r) => (r.id === id ? { ...r, ...patch } : r)));
  }

  function removeRoom(id: string) {
    onChange(rooms.filter((r) => r.id !== id));
  }

  return (
    <div>
      <div className="field-grid" style={{ marginBottom: 14 }}>
        <div className="field">
          <label>Encoding ของไฟล์ CSV (ไม่เกี่ยวกับ .xlsx/.pdf)</label>
          <select value={encoding} onChange={(e) => setEncoding(e.target.value as RosterEncoding | 'auto')}>
            <option value="auto">ตรวจจับอัตโนมัติ (แนะนำ)</option>
            <option value="tis-620">TIS-620 / Windows-874 (ไฟล์จาก ศธ.02)</option>
            <option value="utf-8">UTF-8</option>
          </select>
        </div>
      </div>

      <div
        className={`dropzone${dragOver ? ' dragover' : ''}`}
        onClick={() => inputRef.current?.click()}
        onDragOver={(e) => {
          e.preventDefault();
          setDragOver(true);
        }}
        onDragLeave={() => setDragOver(false)}
        onDrop={onDrop}
      >
        {busy
          ? 'กำลังอ่านไฟล์…'
          : 'ลากไฟล์รายชื่อมาวาง (.csv, .xlsx, .xls, .pdf) หรือคลิกเพื่อเลือกไฟล์ (เลือกได้หลายไฟล์ = หลายห้อง)'}
        <input
          ref={inputRef}
          type="file"
          accept=".csv,.xlsx,.xls,.pdf"
          multiple
          style={{ position: 'absolute', width: 1, height: 1, opacity: 0, overflow: 'hidden', clip: 'rect(0 0 0 0)' }}
          onChange={(e) => {
            if (e.target.files?.length) void handleFiles(e.target.files);
            e.target.value = '';
          }}
        />
      </div>

      {fileWarnings.length > 0 && (
        <div className="warning-box" style={{ marginTop: 12 }}>
          <strong>ข้อควรตรวจสอบ</strong>
          <ul>
            {fileWarnings.map((w, i) => (
              <li key={i}>{w}</li>
            ))}
          </ul>
        </div>
      )}

      {rooms.map((room) => (
        <div className="room-card" key={room.id}>
          <div className="room-info">
            <input
              className="room-name-input"
              value={room.label}
              onChange={(e) => updateRoom(room.id, { label: e.target.value })}
            />
            <div className="room-meta">
              {room.sourceFileName} — {room.students.length} คน
            </div>
          </div>
          <button className="btn-danger" onClick={() => removeRoom(room.id)}>
            ลบห้องนี้
          </button>
        </div>
      ))}

      {rooms.length === 0 && <p className="help-text">ยังไม่มีห้อง — อัปโหลดไฟล์รายชื่ออย่างน้อย 1 ไฟล์</p>}
    </div>
  );
}
