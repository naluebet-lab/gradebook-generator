import type { GradeBand } from '../lib/types';

interface Props {
  bands: GradeBand[];
  onChange: (bands: GradeBand[]) => void;
}

export default function GradeBandsEditor({ bands, onChange }: Props) {
  const sorted = [...bands].sort((a, b) => b.min - a.min);

  function update(idx: number, patch: Partial<GradeBand>) {
    const next = [...sorted];
    next[idx] = { ...next[idx], ...patch };
    onChange(next);
  }

  function remove(idx: number) {
    onChange(sorted.filter((_, i) => i !== idx));
  }

  function addBand() {
    onChange([...sorted, { min: 0, grade: '0' }]);
  }

  return (
    <div>
      <table>
        <thead>
          <tr>
            <th style={{ width: 140 }}>คะแนนต่ำสุดของช่วง</th>
            <th style={{ width: 100 }}>เกรด</th>
            <th style={{ width: 50 }}></th>
          </tr>
        </thead>
        <tbody>
          {sorted.map((b, i) => (
            <tr key={i}>
              <td>
                <input
                  type="number"
                  min={0}
                  max={100}
                  value={b.min}
                  onChange={(e) => update(i, { min: Number(e.target.value) })}
                />
              </td>
              <td>
                <input type="text" value={b.grade} onChange={(e) => update(i, { grade: e.target.value })} />
              </td>
              <td>
                <button className="btn-ghost" onClick={() => remove(i)}>
                  ✕
                </button>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
      <div style={{ marginTop: 10 }}>
        <button onClick={addBand}>+ เพิ่มช่วงคะแนน</button>
      </div>
      <p className="help-text">เรียงจากมากไปน้อยอัตโนมัติ นักเรียนที่ขาดเรียนเกินเกณฑ์จะได้ "ขร." แทนเกรดตัวเลขเสมอ</p>
    </div>
  );
}
