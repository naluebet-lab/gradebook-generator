import type { SectionConfig } from '../lib/types';
import { DEFAULT_SECTION_COLORS } from '../lib/types';

interface Props {
  sections: SectionConfig[];
  onChange: (sections: SectionConfig[]) => void;
}

export default function SectionsEditor({ sections, onChange }: Props) {
  const total = sections.reduce((s, sec) => s + (Number(sec.fullScore) || 0), 0);

  function update(id: string, patch: Partial<SectionConfig>) {
    onChange(sections.map((s) => (s.id === id ? { ...s, ...patch } : s)));
  }

  function remove(id: string) {
    onChange(sections.filter((s) => s.id !== id));
  }

  function addSection(type: 'scale' | 'behavior') {
    const color = DEFAULT_SECTION_COLORS[sections.length % DEFAULT_SECTION_COLORS.length];
    onChange([
      ...sections,
      {
        id: crypto.randomUUID(),
        name: type === 'behavior' ? 'จิตพิสัย' : 'หมวดใหม่',
        type,
        fullScore: 0,
        rawCount: type === 'behavior' ? 3 : 1,
        colors: color,
      },
    ]);
  }

  function move(id: string, dir: -1 | 1) {
    const idx = sections.findIndex((s) => s.id === id);
    const target = idx + dir;
    if (target < 0 || target >= sections.length) return;
    const next = [...sections];
    [next[idx], next[target]] = [next[target], next[idx]];
    onChange(next);
  }

  return (
    <div>
      <table>
        <thead>
          <tr>
            <th style={{ width: 28 }}></th>
            <th>ชื่อหมวด</th>
            <th style={{ width: 100 }}>ประเภท</th>
            <th style={{ width: 90 }}>คะแนนเต็ม</th>
            <th style={{ width: 110 }}>จำนวนช่องดิบ</th>
            <th style={{ width: 90 }}></th>
          </tr>
        </thead>
        <tbody>
          {sections.map((s, i) => (
            <tr key={s.id}>
              <td>
                <span className="color-swatch" style={{ background: `#${s.colors.header}` }} />
              </td>
              <td>
                <input type="text" value={s.name} onChange={(e) => update(s.id, { name: e.target.value })} />
              </td>
              <td>
                <select
                  value={s.type}
                  onChange={(e) => {
                    const type = e.target.value as SectionConfig['type'];
                    update(s.id, { type, rawCount: type === 'behavior' ? 3 : s.rawCount || 1 });
                  }}
                >
                  <option value="scale">เทียบสัดส่วน</option>
                  <option value="behavior">พฤติกรรม</option>
                </select>
              </td>
              <td>
                <input
                  type="number"
                  min={0}
                  value={s.fullScore}
                  onChange={(e) => update(s.id, { fullScore: Number(e.target.value) })}
                />
              </td>
              <td>
                {s.type === 'behavior' ? (
                  <span className="help-text">บวก / ลบ / ขาด</span>
                ) : (
                  <input
                    type="number"
                    min={1}
                    value={s.rawCount}
                    onChange={(e) => update(s.id, { rawCount: Math.max(1, Number(e.target.value)) })}
                  />
                )}
              </td>
              <td>
                <div className="row-actions">
                  <button className="btn-ghost" title="เลื่อนขึ้น" onClick={() => move(s.id, -1)} disabled={i === 0}>
                    ↑
                  </button>
                  <button
                    className="btn-ghost"
                    title="เลื่อนลง"
                    onClick={() => move(s.id, 1)}
                    disabled={i === sections.length - 1}
                  >
                    ↓
                  </button>
                  <button className="btn-ghost" title="ลบ" onClick={() => remove(s.id)}>
                    ✕
                  </button>
                </div>
              </td>
            </tr>
          ))}
        </tbody>
      </table>

      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginTop: 12 }}>
        <div className="row-actions">
          <button onClick={() => addSection('scale')}>+ เพิ่มหมวดเทียบสัดส่วน</button>
          <button onClick={() => addSection('behavior')}>+ เพิ่มหมวดพฤติกรรม</button>
        </div>
        <span className={`badge ${total === 100 ? 'badge-ok' : 'badge-warn'}`}>
          รวมคะแนนเต็ม {total} / 100 {total === 100 ? '✓' : '⚠'}
        </span>
      </div>
      <p className="help-text">
        หมวด "เทียบสัดส่วน" ใช้สำหรับคะแนนที่คิดจากผลรวมคะแนนดิบเทียบเป็นสัดส่วน (เช่น ทฤษฎี ปฏิบัติ กลางภาค ปลายภาค) หมวด
        "พฤติกรรม" ใช้สำหรับจิตพิสัย เริ่มจากคะแนนเต็มแล้วบวก/ลบ และหักคะแนนตามจำนวนครั้งที่ขาดเรียน
      </p>
    </div>
  );
}
