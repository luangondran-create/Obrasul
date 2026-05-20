import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";

// ══════════════════════════════════════════════════════════
//  OBRASUL — Planejador de Equipes
// ══════════════════════════════════════════════════════════

const SK = "obrasul-planner-v1";

const C = {
  bg: "#080808", surface: "#111", card: "#191919",
  border: "#272727", accent: "#F97316",
  success: "#22C55E", successBg: "#052E16",
  danger: "#EF4444", text: "#F0F0F0",
  sub: "#666", dim: "#333",
};

// ── Persistence ─────────────────────────────────────────

async function loadDB() {
  try { const r = await window.storage.get(SK); return r ? JSON.parse(r.value) : { obras: [] }; }
  catch { return { obras: [] }; }
}
async function saveDB(d) {
  try { await window.storage.set(SK, JSON.stringify(d)); } catch (e) { console.error(e); }
}

// ── Utils ────────────────────────────────────────────────

const uid = () => `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;

function compressImage(file) {
  return new Promise(res => {
    const reader = new FileReader();
    reader.onload = ({ target }) => {
      const img = new Image();
      img.onload = () => {
        const MAX = 720;
        let [w, h] = [img.width, img.height];
        if (w > MAX) { h = Math.round(h * MAX / w); w = MAX; }
        const c = document.createElement("canvas");
        [c.width, c.height] = [w, h];
        c.getContext("2d").drawImage(img, 0, 0, w, h);
        res(c.toDataURL("image/jpeg", 0.68));
      };
      img.src = target.result;
    };
    reader.readAsDataURL(file);
  });
}

const PT_DAYS = ["DOM", "SEG", "TER", "QUA", "QUI", "SEX", "SÁB"];
const PT_MONTHS = ["JAN","FEV","MAR","ABR","MAI","JUN","JUL","AGO","SET","OUT","NOV","DEZ"];

const isoDate = (d = new Date()) => d.toISOString().slice(0, 10);

function getWeekDays(offset = 0) {
  const d = new Date();
  const toMon = d.getDay() === 0 ? -6 : 1 - d.getDay();
  d.setDate(d.getDate() + toMon + offset * 7);
  d.setHours(12, 0, 0, 0);
  return Array.from({ length: 6 }, (_, i) => {
    const dd = new Date(d); dd.setDate(d.getDate() + i); return isoDate(dd);
  });
}

function fmtDay(iso) {
  const d = new Date(iso + "T12:00:00");
  return `${PT_DAYS[d.getDay()]} ${d.getDate()}/${String(d.getMonth() + 1).padStart(2, "0")}`;
}

function weekLabel(offset) {
  const days = getWeekDays(offset);
  const a = new Date(days[0] + "T12:00:00");
  const b = new Date(days[5] + "T12:00:00");
  return a.getMonth() === b.getMonth()
    ? `${a.getDate()}–${b.getDate()} ${PT_MONTHS[a.getMonth()]}`
    : `${a.getDate()} ${PT_MONTHS[a.getMonth()]} – ${b.getDate()} ${PT_MONTHS[b.getMonth()]}`;
}

// ── Shared UI ────────────────────────────────────────────

const AppHeader = ({ title, sub, back, right }) => (
  <div style={{
    background: C.surface, borderBottom: `1px solid ${C.border}`,
    padding: "14px 16px", position: "sticky", top: 0, zIndex: 50,
    display: "flex", alignItems: "center", gap: 10,
  }}>
    {back && (
      <button onClick={back} style={{ background: "none", border: "none", color: C.text, fontSize: 26, lineHeight: 1, padding: "2px 8px 2px 0", cursor: "pointer" }}>
        ←
      </button>
    )}
    <div style={{ flex: 1, minWidth: 0 }}>
      <div style={{
        fontFamily: "'Barlow Condensed', sans-serif",
        fontWeight: 800, fontSize: back ? 20 : 28,
        color: back ? C.text : C.accent,
        textTransform: "uppercase", letterSpacing: back ? 0.5 : 2,
        lineHeight: 1.1, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis",
      }}>{title}</div>
      {sub && <div style={{ fontSize: 11, color: C.sub, marginTop: 2, textTransform: "uppercase", letterSpacing: 1 }}>{sub}</div>}
    </div>
    {right}
  </div>
);

const FAB = ({ onClick }) => (
  <button onClick={onClick} style={{
    position: "fixed", bottom: 24, right: 20,
    width: 58, height: 58, borderRadius: "50%",
    background: C.accent, color: "#fff", border: "none",
    fontSize: 32, lineHeight: 1, cursor: "pointer",
    display: "flex", alignItems: "center", justifyContent: "center",
    boxShadow: `0 6px 28px ${C.accent}55`, zIndex: 40,
    fontFamily: "'Barlow Condensed', sans-serif", fontWeight: 300,
  }}>+</button>
);

const Pill = ({ done }) => (
  <span style={{
    display: "inline-flex", alignItems: "center", gap: 4,
    padding: "4px 10px", borderRadius: 6, fontSize: 12, fontWeight: 700,
    letterSpacing: 0.5, textTransform: "uppercase",
    fontFamily: "'Barlow Condensed', sans-serif",
    background: done ? C.successBg : "#1A1000",
    color: done ? C.success : "#D97706",
    border: `1px solid ${done ? "#166534" : "#854D0E"}`,
  }}>
    {done ? "✓ Concluída" : "● Pendente"}
  </span>
);

const ProgressBar = ({ pct }) => (
  <div style={{ background: C.dim, borderRadius: 3, height: 3, overflow: "hidden" }}>
    <div style={{ width: `${pct}%`, height: "100%", background: pct === 100 ? C.success : C.accent, transition: "width .5s ease" }} />
  </div>
);

const NavBtn = ({ onClick, children }) => (
  <button onClick={onClick} style={{
    background: "none", border: `1px solid ${C.border}`, color: C.text,
    width: 38, height: 38, borderRadius: 9, fontSize: 22,
    display: "flex", alignItems: "center", justifyContent: "center", cursor: "pointer",
  }}>{children}</button>
);

const Sheet = ({ title, onClose, children }) => (
  <div style={{ position: "fixed", inset: 0, zIndex: 200, display: "flex", flexDirection: "column", justifyContent: "flex-end" }}>
    <div onClick={onClose} style={{ position: "absolute", inset: 0, background: "#000000CC" }} />
    <div style={{
      position: "relative", background: C.surface,
      borderRadius: "22px 22px 0 0", borderTop: `1px solid ${C.border}`,
      padding: "16px 16px 44px", maxHeight: "92vh", overflowY: "auto",
    }}>
      <div style={{ width: 40, height: 4, background: C.dim, borderRadius: 2, margin: "0 auto 18px" }} />
      <div style={{
        fontFamily: "'Barlow Condensed', sans-serif",
        fontSize: 24, fontWeight: 800, letterSpacing: 2,
        textTransform: "uppercase", color: C.accent, marginBottom: 20,
      }}>{title}</div>
      {children}
    </div>
  </div>
);

const Field = ({ label, value, onChange, placeholder, required }) => (
  <div style={{ marginBottom: 14 }}>
    <label style={{
      display: "block", fontSize: 11,
      fontFamily: "'Barlow Condensed', sans-serif", fontWeight: 700,
      letterSpacing: 1.5, textTransform: "uppercase", color: C.sub, marginBottom: 6,
    }}>
      {label}{required && <span style={{ color: C.accent }}> *</span>}
    </label>
    <input
      type="text" value={value}
      onChange={e => onChange(e.target.value)}
      placeholder={placeholder}
      style={{
        display: "block", width: "100%",
        background: C.card, border: `1px solid ${C.border}`,
        borderRadius: 10, padding: "13px 14px",
        color: C.text, fontSize: 16, outline: "none",
        fontFamily: "'Barlow', sans-serif",
      }}
    />
  </div>
);

const PrimaryBtn = ({ label, onClick, disabled, color }) => (
  <button onClick={onClick} disabled={disabled} style={{
    display: "block", width: "100%",
    background: disabled ? C.dim : (color || C.accent),
    color: "#fff", border: "none", borderRadius: 12,
    padding: "16px", marginTop: 6, cursor: disabled ? "default" : "pointer",
    fontFamily: "'Barlow Condensed', sans-serif",
    fontSize: 18, fontWeight: 800, letterSpacing: 2,
    textTransform: "uppercase", opacity: disabled ? 0.5 : 1,
    boxShadow: disabled ? "none" : `0 4px 20px ${(color || C.accent)}44`,
  }}>{label}</button>
);

// ── Views ────────────────────────────────────────────────

function ListView({ obras, onSelect, onAdd, onDelete }) {
  const [del, setDel] = useState(null);
  return (
    <div>
      <AppHeader
        title="OBRASUL"
        sub="Planejamento de Equipes"
        right={
          <span style={{
            background: `${C.accent}1A`, color: C.accent,
            border: `1px solid ${C.accent}44`, borderRadius: 6,
            padding: "4px 10px", fontSize: 12,
            fontFamily: "'Barlow Condensed', sans-serif", fontWeight: 700, letterSpacing: 1,
          }}>
            {obras.length} {obras.length === 1 ? "OBRA" : "OBRAS"}
          </span>
        }
      />
      <div style={{ padding: "16px 16px 100px" }}>
        {obras.length === 0 ? (
          <div style={{ textAlign: "center", padding: "64px 24px", color: C.sub }}>
            <div style={{ fontSize: 56, marginBottom: 14, opacity: 0.2 }}>🏗️</div>
            <div style={{ fontFamily: "'Barlow Condensed', sans-serif", fontSize: 22, fontWeight: 800, letterSpacing: 1, textTransform: "uppercase", marginBottom: 8 }}>
              Nenhuma obra cadastrada
            </div>
            <div style={{ fontSize: 14, color: C.dim }}>
              Toque em <strong style={{ color: C.accent }}>+</strong> para adicionar sua primeira obra
            </div>
          </div>
        ) : obras.map(o => {
          const total = o.tasks?.length || 0;
          const done = o.tasks?.filter(t => t.concluida).length || 0;
          const pct = total ? Math.round(done / total * 100) : 0;
          return (
            <div key={o.id} style={{
              background: C.card, border: `1px solid ${C.border}`,
              borderRadius: 14, marginBottom: 12, overflow: "hidden",
            }}>
              <div onClick={() => onSelect(o.id)} style={{ padding: "16px", cursor: "pointer" }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 10 }}>
                  <div style={{
                    fontFamily: "'Barlow Condensed', sans-serif",
                    fontSize: 22, fontWeight: 800, textTransform: "uppercase",
                    letterSpacing: 0.3, flex: 1, marginRight: 8, lineHeight: 1.2,
                  }}>{o.nome}</div>
                  <span style={{ color: C.accent, fontSize: 22 }}>›</span>
                </div>
                <div style={{ display: "flex", gap: 14, marginBottom: 12, flexWrap: "wrap" }}>
                  {o.responsavel && (
                    <div style={{ fontSize: 12, color: C.sub }}>
                      <span style={{ fontSize: 10, textTransform: "uppercase", letterSpacing: 0.5, color: C.dim }}>Resp. </span>{o.responsavel}
                    </div>
                  )}
                  {o.lider && (
                    <div style={{ fontSize: 12, color: C.sub }}>
                      <span style={{ fontSize: 10, textTransform: "uppercase", letterSpacing: 0.5, color: C.dim }}>Líder </span>{o.lider}
                    </div>
                  )}
                </div>
                <ProgressBar pct={pct} />
                <div style={{ display: "flex", justifyContent: "space-between", marginTop: 7 }}>
                  <span style={{ fontSize: 12, color: C.sub }}>{done} de {total} {total === 1 ? "tarefa" : "tarefas"}</span>
                  <span style={{ fontSize: 12, fontWeight: 700, color: pct === 100 ? C.success : C.accent }}>{pct}%</span>
                </div>
              </div>
              {del === o.id ? (
                <div style={{ borderTop: `1px solid ${C.border}`, padding: "10px 16px", background: "#140000", display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ flex: 1, fontSize: 13, color: "#F87171" }}>Remover esta obra?</span>
                  <button onClick={() => { onDelete(o.id); setDel(null); }}
                    style={{ background: C.danger, color: "#fff", border: "none", borderRadius: 8, padding: "7px 16px", fontSize: 13, fontWeight: 700, cursor: "pointer" }}>
                    Sim
                  </button>
                  <button onClick={() => setDel(null)}
                    style={{ background: "none", color: C.sub, border: `1px solid ${C.border}`, borderRadius: 8, padding: "7px 14px", fontSize: 13, cursor: "pointer" }}>
                    Não
                  </button>
                </div>
              ) : (
                <button onClick={() => setDel(o.id)} style={{
                  display: "block", width: "100%", background: "none", border: "none",
                  borderTop: `1px solid ${C.border}`, color: C.dim, padding: "9px",
                  fontSize: 12, textAlign: "center", textTransform: "uppercase",
                  letterSpacing: 0.5, cursor: "pointer",
                }}>Remover</button>
              )}
            </div>
          );
        })}
      </div>
      <FAB onClick={onAdd} />
    </div>
  );
}

function ObraView({ obra, weekDays, weekOffset, setWeekOffset, onBack, onSelectTask, onAddTask }) {
  const byDay = weekDays.map(day => ({ day, tasks: obra.tasks.filter(t => t.data === day) }));
  const total = byDay.reduce((s, d) => s + d.tasks.length, 0);
  const done = byDay.reduce((s, d) => s + d.tasks.filter(t => t.concluida).length, 0);

  return (
    <div>
      <AppHeader
        title={obra.nome}
        sub={[obra.obreiro, obra.lider ? `Líder: ${obra.lider}` : ""].filter(Boolean).join(" · ")}
        back={onBack}
      />
      {/* Week navigator */}
      <div style={{
        background: C.surface, borderBottom: `1px solid ${C.border}`,
        padding: "10px 16px", display: "flex", alignItems: "center", justifyContent: "space-between",
      }}>
        <NavBtn onClick={() => setWeekOffset(n => n - 1)}>‹</NavBtn>
        <div style={{ textAlign: "center" }}>
          <div style={{
            fontFamily: "'Barlow Condensed', sans-serif",
            fontSize: 19, fontWeight: 700, textTransform: "uppercase", letterSpacing: 1,
          }}>{weekLabel(weekOffset)}</div>
          <div style={{ fontSize: 11, color: C.sub }}>
            {total ? `${done}/${total} concluídas esta semana` : "Sem tarefas nessa semana"}
          </div>
        </div>
        <NavBtn onClick={() => setWeekOffset(n => n + 1)}>›</NavBtn>
      </div>

      <div style={{ padding: "12px 16px 100px" }}>
        {byDay.map(({ day, tasks }) => (
          <div key={day} style={{ marginBottom: 20 }}>
            <div style={{
              fontFamily: "'Barlow Condensed', sans-serif",
              fontSize: 13, fontWeight: 700, color: C.sub,
              letterSpacing: 2, textTransform: "uppercase",
              padding: "6px 0", borderBottom: `1px solid ${C.border}`, marginBottom: 8,
              display: "flex", justifyContent: "space-between",
            }}>
              <span>{fmtDay(day)}</span>
              {tasks.length > 0 && (
                <span style={{ color: tasks.filter(t => t.concluida).length === tasks.length ? C.success : C.dim }}>
                  {tasks.filter(t => t.concluida).length}/{tasks.length}
                </span>
              )}
            </div>
            {tasks.length === 0 ? (
              <div style={{ color: C.dim, fontSize: 13, paddingLeft: 2 }}>—</div>
            ) : tasks.map(task => (
              <div key={task.id} onClick={() => onSelectTask(task.id)} style={{
                background: C.card,
                border: `1px solid ${task.concluida ? "#166534" : C.border}`,
                borderLeft: `3px solid ${task.concluida ? C.success : C.accent}`,
                borderRadius: 10, padding: "12px", marginBottom: 8,
                cursor: "pointer", display: "flex", alignItems: "center", gap: 10,
              }}>
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{
                    fontFamily: "'Barlow Condensed', sans-serif",
                    fontSize: 17, fontWeight: 700, textTransform: "uppercase",
                    letterSpacing: 0.3, marginBottom: 3,
                    overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap",
                  }}>{task.oque}</div>
                  <div style={{ fontSize: 12, color: C.sub, display: "flex", gap: 12 }}>
                    {task.onde && <span>📍 {task.onde}</span>}
                    {task.prazo && <span>⏱ {task.prazo}</span>}
                  </div>
                </div>
                <span style={{ fontSize: 22, color: task.concluida ? C.success : C.accent, flexShrink: 0 }}>
                  {task.concluida ? "✓" : "›"}
                </span>
              </div>
            ))}
          </div>
        ))}
      </div>
      <FAB onClick={onAddTask} />
    </div>
  );
}

function TaskView({ task, onBack, onComplete, onDelete }) {
  const [foto, setFoto] = useState(task.foto || null);
  const [delConf, setDelConf] = useState(false);
  const fileRef = useRef();

  useEffect(() => { setFoto(task.foto || null); }, [task.id]);

  async function handleFile(e) {
    const f = e.target.files?.[0];
    if (f) setFoto(await compressImage(f));
  }

  const details = [
    { label: "Data", value: fmtDay(task.data) },
    { label: "Local", value: task.onde },
    { label: "O que será feito", value: task.oque },
    { label: "Prazo / Horário", value: task.prazo },
  ].filter(d => d.value);

  return (
    <div>
      <AppHeader title="Detalhes da Tarefa" back={onBack} />
      <div style={{ padding: "16px 16px 100px" }}>
        {/* Status */}
        <div style={{ marginBottom: 18 }}>
          <Pill done={task.concluida} />
          {task.concluida && task.dataConclusao && (
            <div style={{ fontSize: 12, color: C.sub, marginTop: 7 }}>
              Concluída em {new Date(task.dataConclusao).toLocaleDateString("pt-BR", {
                day: "2-digit", month: "2-digit", year: "numeric",
                hour: "2-digit", minute: "2-digit",
              })}
            </div>
          )}
        </div>

        {/* Details */}
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden", marginBottom: 16 }}>
          {details.map((d, i) => (
            <div key={i} style={{
              padding: "12px 16px",
              borderBottom: i < details.length - 1 ? `1px solid ${C.border}` : "none",
            }}>
              <div style={{ fontSize: 10, textTransform: "uppercase", letterSpacing: 1, color: C.sub, fontFamily: "'Barlow Condensed', sans-serif", fontWeight: 700, marginBottom: 3 }}>{d.label}</div>
              <div style={{ fontSize: 15 }}>{d.value}</div>
            </div>
          ))}
        </div>

        {/* Photo */}
        <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden", marginBottom: 16 }}>
          <div style={{
            padding: "10px 16px", borderBottom: `1px solid ${C.border}`,
            fontFamily: "'Barlow Condensed', sans-serif", fontSize: 13,
            fontWeight: 700, letterSpacing: 1.5, textTransform: "uppercase", color: C.sub,
          }}>Foto de Registro</div>

          {foto ? (
            <>
              <img src={foto} alt="Registro" style={{ width: "100%", display: "block", maxHeight: 340, objectFit: "cover" }} />
              {!task.concluida && (
                <button onClick={() => { setFoto(null); if (fileRef.current) fileRef.current.value = ""; }} style={{
                  display: "block", width: "100%", background: "none", border: "none",
                  borderTop: `1px solid ${C.border}`, color: "#F87171", padding: "10px",
                  fontSize: 13, textTransform: "uppercase", letterSpacing: 0.5, cursor: "pointer",
                }}>Remover foto</button>
              )}
            </>
          ) : !task.concluida ? (
            <div onClick={() => fileRef.current?.click()} style={{
              padding: "32px 16px", textAlign: "center", cursor: "pointer", color: C.sub,
            }}>
              <div style={{ fontSize: 44, marginBottom: 10 }}>📷</div>
              <div style={{ fontFamily: "'Barlow Condensed', sans-serif", fontSize: 18, fontWeight: 700, textTransform: "uppercase" }}>
                Adicionar Foto
              </div>
              <div style={{ fontSize: 12, marginTop: 4, color: C.dim }}>Toque para tirar ou escolher da galeria</div>
            </div>
          ) : (
            <div style={{ padding: "22px", textAlign: "center", color: C.dim, fontSize: 13 }}>Sem foto registrada</div>
          )}

          <input ref={fileRef} type="file" accept="image/*" capture="environment" onChange={handleFile} style={{ display: "none" }} />
        </div>

        {/* Complete button */}
        {!task.concluida && (
          <PrimaryBtn
            label="✓ Marcar como Concluída"
            onClick={() => onComplete(task.id, foto)}
            color={C.success}
          />
        )}

        <div style={{ height: 12 }} />

        {/* Delete */}
        {!delConf ? (
          <button onClick={() => setDelConf(true)} style={{
            display: "block", width: "100%", background: "none",
            border: `1px solid ${C.border}`, color: C.sub, borderRadius: 12,
            padding: "13px", cursor: "pointer",
            fontFamily: "'Barlow Condensed', sans-serif",
            fontSize: 14, letterSpacing: 1, textTransform: "uppercase",
          }}>Remover Tarefa</button>
        ) : (
          <div style={{ display: "flex", gap: 8 }}>
            <button onClick={() => { onDelete(task.id); onBack(); }} style={{
              flex: 1, background: C.danger, color: "#fff", border: "none",
              borderRadius: 12, padding: "13px", fontSize: 14, fontWeight: 700, cursor: "pointer",
            }}>Confirmar</button>
            <button onClick={() => setDelConf(false)} style={{
              flex: 1, background: C.card, color: C.text,
              border: `1px solid ${C.border}`, borderRadius: 12, padding: "13px", fontSize: 14, cursor: "pointer",
            }}>Cancelar</button>
          </div>
        )}
      </div>
    </div>
  );
}

// ── Modals ───────────────────────────────────────────────

function AddObraModal({ onClose, onSave }) {
  const [f, setF] = useState({ nome: "", responsavel: "", obreiro: "", lider: "" });
  const upd = k => v => setF(p => ({ ...p, [k]: v }));
  return (
    <Sheet title="Nova Obra" onClose={onClose}>
      <Field label="Nome da Obra" value={f.nome} onChange={upd("nome")} placeholder="Ex: Residencial Atlântico" required />
      <Field label="Responsável pela Obra" value={f.responsavel} onChange={upd("responsavel")} placeholder="Nome do responsável" />
      <Field label="Obreiro" value={f.obreiro} onChange={upd("obreiro")} placeholder="Nome do obreiro" />
      <Field label="Líder de Obra" value={f.lider} onChange={upd("lider")} placeholder="Nome do líder" />
      <PrimaryBtn label="Salvar Obra" onClick={() => f.nome.trim() && onSave(f)} disabled={!f.nome.trim()} />
    </Sheet>
  );
}

function AddTaskModal({ onClose, onSave, weekDays }) {
  const today = isoDate();
  const [f, setF] = useState({
    data: weekDays.includes(today) ? today : weekDays[0],
    onde: "", oque: "", prazo: "",
  });
  const upd = k => v => setF(p => ({ ...p, [k]: v }));
  const valid = f.onde.trim() && f.oque.trim();

  return (
    <Sheet title="Nova Tarefa" onClose={onClose}>
      <div style={{ marginBottom: 16 }}>
        <div style={{
          fontSize: 11, fontFamily: "'Barlow Condensed', sans-serif", fontWeight: 700,
          letterSpacing: 1.5, textTransform: "uppercase", color: C.sub, marginBottom: 8,
        }}>
          Data <span style={{ color: C.accent }}>*</span>
        </div>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
          {weekDays.map(day => (
            <button key={day} onClick={() => upd("data")(day)} style={{
              background: f.data === day ? C.accent : C.card,
              border: `1px solid ${f.data === day ? C.accent : C.border}`,
              color: f.data === day ? "#fff" : C.sub,
              borderRadius: 8, padding: "8px 10px",
              fontFamily: "'Barlow Condensed', sans-serif",
              fontSize: 13, fontWeight: 600, cursor: "pointer",
            }}>{fmtDay(day)}</button>
          ))}
        </div>
      </div>
      <Field label="Local / Onde" value={f.onde} onChange={upd("onde")} placeholder="Ex: Fachada Norte, 3º andar" required />
      <Field label="O que será feito" value={f.oque} onChange={upd("oque")} placeholder="Descreva a atividade" required />
      <Field label="Prazo / Horário" value={f.prazo} onChange={upd("prazo")} placeholder="Ex: 08h–12h" />
      <PrimaryBtn label="Adicionar Tarefa" onClick={() => valid && onSave(f)} disabled={!valid} />
    </Sheet>
  );
}

// ── Main App ─────────────────────────────────────────────

export default function App() {
  const [db, setDb] = useState({ obras: [] });
  const [ready, setReady] = useState(false);
  const [view, setView] = useState("list");
  const [obraId, setObraId] = useState(null);
  const [taskId, setTaskId] = useState(null);
  const [modal, setModal] = useState(null);
  const [weekOff, setWeekOff] = useState(0);

  useEffect(() => { loadDB().then(d => { setDb(d); setReady(true); }); }, []);
  useEffect(() => { if (ready) saveDB(db); }, [db, ready]);

  function mut(fn) {
    setDb(prev => { const next = JSON.parse(JSON.stringify(prev)); fn(next); return next; });
  }

  const obra = db.obras.find(o => o.id === obraId);
  const task = obra?.tasks?.find(t => t.id === taskId);
  const weekDays = getWeekDays(weekOff);

  if (!ready) return (
    <div style={{ background: C.bg, minHeight: "100vh", display: "flex", alignItems: "center", justifyContent: "center" }}>
      <div style={{ color: C.accent, fontFamily: "'Barlow Condensed', sans-serif", fontSize: 24, letterSpacing: 4 }}>OBRASUL</div>
    </div>
  );

  return (
    <div style={{ background: C.bg, color: C.text, minHeight: "100vh", maxWidth: 480, margin: "0 auto", fontFamily: "'Barlow', sans-serif" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@400;600;700;800&family=Barlow:wght@400;500;600&display=swap');
        * { box-sizing: border-box; }
        ::-webkit-scrollbar { display: none; }
        input::placeholder { color: #383838; }
        input:focus { border-color: #F97316 !important; outline: none; }
        button:active { opacity: 0.75; }
      `}</style>

      {view === "list" && (
        <ListView
          obras={db.obras}
          onSelect={id => { setObraId(id); setView("obra"); setWeekOff(0); }}
          onAdd={() => setModal("addObra")}
          onDelete={id => mut(d => { d.obras = d.obras.filter(o => o.id !== id); })}
        />
      )}

      {view === "obra" && obra && (
        <ObraView
          obra={obra}
          weekDays={weekDays}
          weekOffset={weekOff}
          setWeekOffset={setWeekOff}
          onBack={() => { setView("list"); setObraId(null); }}
          onSelectTask={id => { setTaskId(id); setView("task"); }}
          onAddTask={() => setModal("addTask")}
        />
      )}

      {view === "task" && task && (
        <TaskView
          task={task}
          onBack={() => { setView("obra"); setTaskId(null); }}
          onComplete={(tid, foto) => {
            mut(d => {
              const t = d.obras.find(o => o.id === obraId)?.tasks.find(t => t.id === tid);
              if (t) { t.concluida = true; t.foto = foto; t.dataConclusao = new Date().toISOString(); }
            });
            setView("obra"); setTaskId(null);
          }}
          onDelete={tid => {
            mut(d => {
              const o = d.obras.find(o => o.id === obraId);
              if (o) o.tasks = o.tasks.filter(t => t.id !== tid);
            });
          }}
        />
      )}

      {modal === "addObra" && (
        <AddObraModal
          onClose={() => setModal(null)}
          onSave={f => {
            mut(d => d.obras.unshift({ id: uid(), ...f, tasks: [], createdAt: new Date().toISOString() }));
            setModal(null);
          }}
        />
      )}

      {modal === "addTask" && (
        <AddTaskModal
          onClose={() => setModal(null)}
          onSave={f => {
            mut(d => d.obras.find(o => o.id === obraId)?.tasks.push({
              id: uid(), ...f, concluida: false, foto: null, dataConclusao: null,
            }));
            setModal(null);
          }}
          weekDays={weekDays}
        />
      )}
    </div>
  );
}
