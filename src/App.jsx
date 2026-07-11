import React, { useState, useEffect, useCallback, useMemo } from "react";
import {
  Users, UserPlus, Trash2, X, Plus, ChevronRight,
  BarChart3, Undo2, Send, Zap, Shield, Hand, Check,
  Waves, Search, Anchor, Calendar, FileDown, ChevronLeft
} from "lucide-react";
import * as XLSX from "xlsx";

const CATEGORIES = ["Pre Mini", "Mini", "Intermedia", "Juvenil"];

const FUNDAMENTOS = [
  { key: "saque", label: "Saque", icon: Send, color: "#3FB8AE" },
  { key: "ataque", label: "Ataque", icon: Zap, color: "#D9A544" },
  { key: "bloqueo", label: "Bloqueo", icon: Shield, color: "#5B8DBE" },
  { key: "recibo", label: "Recibo", icon: Hand, color: "#7BC67E" },
];

const ACIERTO_COLOR = "#7BC67E";
const ERROR_COLOR = "#E2664B";

const STORAGE_KEY = "atlantis-data-v2";

function uid() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
}
function todayISO() {
  return new Date().toISOString().slice(0, 10);
}
function fmtDate(iso) {
  if (!iso) return "";
  const [y, m, d] = iso.split("-");
  return `${d}/${m}/${y}`;
}
function emptyTotals() {
  const t = {};
  FUNDAMENTOS.forEach((f) => (t[f.key] = { acierto: 0, error: 0 }));
  return t;
}
function loadFont() {
  if (document.getElementById("atlantis-fonts")) return;
  const link = document.createElement("link");
  link.id = "atlantis-fonts";
  link.rel = "stylesheet";
  link.href =
    "https://fonts.googleapis.com/css2?family=Bebas+Neue&family=Inter:wght@400;500;600;700;800&display=swap";
  document.head.appendChild(link);
}

export default function AtlantisAcademy() {
  const [tab, setTab] = useState("equipo");
  const [players, setPlayers] = useState([]);
  const [matches, setMatches] = useState([]);
  const [records, setRecords] = useState([]);
  const [activeMatchId, setActiveMatchId] = useState(null);
  const [ready, setReady] = useState(false);
  const [error, setError] = useState(null);

  useEffect(() => {
    loadFont();
    (async () => {
      try {
        const res = await window.storage.get(STORAGE_KEY, false);
        if (res && res.value) {
          const parsed = JSON.parse(res.value);
          setPlayers(parsed.players || []);
          setMatches(parsed.matches || []);
          setRecords(parsed.records || []);
          setActiveMatchId(parsed.activeMatchId || null);
        }
      } catch (e) {
        // sin datos todavía
      } finally {
        setReady(true);
      }
    })();
  }, []);

  const persist = useCallback(async (p, m, r, activeId) => {
    try {
      await window.storage.set(
        STORAGE_KEY,
        JSON.stringify({ players: p, matches: m, records: r, activeMatchId: activeId }),
        false
      );
    } catch (e) {
      setError("No se pudo guardar. Intenta de nuevo.");
      setTimeout(() => setError(null), 3000);
    }
  }, []);

  const addPlayer = (name, category, number) => {
    const next = [...players, { id: uid(), name, category, number }];
    setPlayers(next);
    persist(next, matches, records, activeMatchId);
  };

  const deletePlayer = (id) => {
    const nextPlayers = players.filter((p) => p.id !== id);
    const nextRecords = records.filter((r) => r.playerId !== id);
    setPlayers(nextPlayers);
    setRecords(nextRecords);
    persist(nextPlayers, matches, nextRecords, activeMatchId);
  };

  const addMatch = (label, date, category) => {
    const m = { id: uid(), label, date, category };
    const next = [...matches, m];
    setMatches(next);
    setActiveMatchId(m.id);
    persist(players, next, records, m.id);
    return m.id;
  };

  const deleteMatch = (id) => {
    const nextMatches = matches.filter((m) => m.id !== id);
    const nextRecords = records.filter((r) => r.matchId !== id);
    const nextActive = activeMatchId === id ? null : activeMatchId;
    setMatches(nextMatches);
    setRecords(nextRecords);
    setActiveMatchId(nextActive);
    persist(players, nextMatches, nextRecords, nextActive);
  };

  const selectMatch = (id) => {
    setActiveMatchId(id);
    persist(players, matches, records, id);
  };

  const addRecord = (playerId, matchId, statKey, result) => {
    const next = [...records, { id: uid(), playerId, matchId, statKey, result, ts: Date.now() }];
    setRecords(next);
    persist(players, matches, next, activeMatchId);
  };

  const undoLast = (playerId, matchId) => {
    const idx = [...records]
      .reverse()
      .findIndex((r) => r.playerId === playerId && r.matchId === matchId);
    if (idx === -1) return;
    const realIdx = records.length - 1 - idx;
    const next = records.filter((_, i) => i !== realIdx);
    setRecords(next);
    persist(players, matches, next, activeMatchId);
  };

  const totalsFor = useCallback(
    (playerId, matchId = null) => {
      const t = emptyTotals();
      for (const r of records) {
        if (r.playerId !== playerId) continue;
        if (matchId && r.matchId !== matchId) continue;
        if (!t[r.statKey]) continue;
        t[r.statKey][r.result] = (t[r.statKey][r.result] || 0) + 1;
      }
      return t;
    },
    [records]
  );

  const exportExcel = () => {
    try {
      const wb = XLSX.utils.book_new();

      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.json_to_sheet(
          players.map((p) => ({ Nombre: p.name, Número: p.number || "", Categoría: p.category }))
        ),
        "Jugadoras"
      );

      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.json_to_sheet(
          matches.map((m) => ({ Fecha: fmtDate(m.date), Partido: m.label, Categoría: m.category }))
        ),
        "Partidos"
      );

      const detalle = records.map((r) => {
        const p = players.find((pl) => pl.id === r.playerId);
        const m = matches.find((mm) => mm.id === r.matchId);
        const f = FUNDAMENTOS.find((ff) => ff.key === r.statKey);
        return {
          Fecha: m ? fmtDate(m.date) : "",
          Partido: m ? m.label : "",
          Categoría: p ? p.category : "",
          Jugadora: p ? p.name : "",
          Fundamento: f ? f.label : r.statKey,
          Resultado: r.result === "acierto" ? "Acierto" : "Error",
        };
      });
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(detalle), "Detalle");

      const resumen = players.map((p) => {
        const t = totalsFor(p.id);
        const row = { Jugadora: p.name, Categoría: p.category };
        FUNDAMENTOS.forEach((f) => {
          row[`${f.label} Acierto`] = t[f.key].acierto;
          row[`${f.label} Error`] = t[f.key].error;
        });
        return row;
      });
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(resumen), "Resumen");

      XLSX.writeFile(wb, "Atlantis_Academy_Estadisticas.xlsx");
    } catch (e) {
      setError("No se pudo exportar el archivo.");
      setTimeout(() => setError(null), 3000);
    }
  };

  if (!ready) {
    return (
      <div style={styles.loadingScreen}>
        <Waves size={40} color="#3FB8AE" />
        <div style={{ fontFamily: "'Bebas Neue', sans-serif", fontSize: 22, letterSpacing: 2, marginTop: 12, color: "#F2E9D8" }}>
          CARGANDO ATLANTIS...
        </div>
      </div>
    );
  }

  const activeMatch = matches.find((m) => m.id === activeMatchId) || null;

  return (
    <div style={styles.app}>
      <style>{globalCss}</style>
      <Header tab={tab} onExport={exportExcel} hasData={players.length > 0} />
      <div style={styles.content}>
        {tab === "equipo" && (
          <EquipoTab players={players} onAdd={addPlayer} onDelete={deletePlayer} />
        )}
        {tab === "registrar" && (
          <RegistrarTab
            players={players}
            matches={matches}
            activeMatch={activeMatch}
            totalsFor={totalsFor}
            onRecord={addRecord}
            onUndo={undoLast}
            onAddMatch={addMatch}
            onSelectMatch={selectMatch}
          />
        )}
        {tab === "historial" && (
          <HistorialTab
            matches={matches}
            players={players}
            totalsFor={totalsFor}
            onDeleteMatch={deleteMatch}
          />
        )}
        {tab === "estadisticas" && (
          <EstadisticasTab players={players} totalsFor={totalsFor} />
        )}
      </div>
      {error && <div style={styles.toastError}>{error}</div>}
      <BottomNav tab={tab} setTab={setTab} />
    </div>
  );
}

/* ---------------- Header ---------------- */

const TAB_TITLES = {
  equipo: "Mi Equipo",
  registrar: "Registrar",
  historial: "Historial",
  estadisticas: "Estadísticas",
};

function Header({ tab, onExport, hasData }) {
  return (
    <div style={styles.header}>
      <div style={styles.headerRow}>
        <div style={styles.medallion}>
          <Anchor size={18} color="#08141F" strokeWidth={2.5} />
        </div>
        <div style={{ flex: 1 }}>
          <div style={styles.brand}>ATLANTIS ACADEMY</div>
          <div style={styles.tabTitle}>{TAB_TITLES[tab]}</div>
        </div>
        {hasData && (
          <button style={styles.exportBtn} onClick={onExport} title="Exportar a Excel">
            <FileDown size={16} color="#08141F" />
          </button>
        )}
      </div>
    </div>
  );
}

/* ---------------- Equipo Tab ---------------- */

function EquipoTab({ players, onAdd, onDelete }) {
  const [category, setCategory] = useState(CATEGORIES[0]);
  const [showForm, setShowForm] = useState(false);
  const [name, setName] = useState("");
  const [number, setNumber] = useState("");
  const [confirmId, setConfirmId] = useState(null);

  const filtered = players.filter((p) => p.category === category);

  const submit = () => {
    if (!name.trim()) return;
    onAdd(name.trim(), category, number.trim());
    setName("");
    setNumber("");
    setShowForm(false);
  };

  return (
    <div>
      <CategoryChips category={category} setCategory={setCategory} />

      <div style={styles.sectionRow}>
        <div style={styles.sectionLabel}>
          {filtered.length} {filtered.length === 1 ? "jugador/a" : "jugadores/as"}
        </div>
        <button style={styles.addBtn} onClick={() => setShowForm((s) => !s)}>
          <UserPlus size={16} color="#08141F" />
          <span>Agregar</span>
        </button>
      </div>

      {showForm && (
        <div style={styles.card}>
          <input
            style={styles.input}
            placeholder="Nombre del jugador/a"
            value={name}
            onChange={(e) => setName(e.target.value)}
          />
          <input
            style={styles.input}
            placeholder="Número (opcional)"
            value={number}
            onChange={(e) => setNumber(e.target.value)}
          />
          <div style={styles.rowGap}>
            <button style={styles.primaryBtn} onClick={submit}>
              <Check size={16} /> Guardar en {category}
            </button>
            <button style={styles.ghostBtn} onClick={() => setShowForm(false)}>
              Cancelar
            </button>
          </div>
        </div>
      )}

      {filtered.length === 0 && !showForm && (
        <EmptyState text={`Todavía no hay jugadores en ${category}.`} />
      )}

      <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
        {filtered.map((p) => (
          <div key={p.id} style={styles.playerRow}>
            <div style={styles.avatarSmall}>
              {p.number ? p.number : p.name.charAt(0).toUpperCase()}
            </div>
            <div style={{ flex: 1 }}>
              <div style={styles.playerName}>{p.name}</div>
              <div style={styles.playerMeta}>{p.category}</div>
            </div>
            {confirmId === p.id ? (
              <div style={styles.rowGap}>
                <button
                  style={styles.dangerBtn}
                  onClick={() => {
                    onDelete(p.id);
                    setConfirmId(null);
                  }}
                >
                  Eliminar
                </button>
                <button style={styles.ghostBtnSmall} onClick={() => setConfirmId(null)}>
                  <X size={14} />
                </button>
              </div>
            ) : (
              <button style={styles.iconBtn} onClick={() => setConfirmId(p.id)}>
                <Trash2 size={16} color="#7FA0B0" />
              </button>
            )}
          </div>
        ))}
      </div>
    </div>
  );
}

/* ---------------- Registrar Tab ---------------- */

function RegistrarTab({ players, matches, activeMatch, totalsFor, onRecord, onUndo, onAddMatch, onSelectMatch }) {
  const [expandedId, setExpandedId] = useState(null);
  const [pulse, setPulse] = useState(null);
  const [showMatchPicker, setShowMatchPicker] = useState(!activeMatch);

  const filtered = activeMatch ? players.filter((p) => p.category === activeMatch.category) : [];

  const handleTap = (playerId, statKey, result) => {
    onRecord(playerId, activeMatch.id, statKey, result);
    setPulse(`${playerId}-${statKey}-${result}`);
    setTimeout(() => setPulse(null), 250);
  };

  if (showMatchPicker) {
    return (
      <MatchPicker
        matches={matches}
        onCreate={(label, date, category) => {
          onAddMatch(label, date, category);
          setShowMatchPicker(false);
        }}
        onSelect={(id) => {
          onSelectMatch(id);
          setShowMatchPicker(false);
        }}
        onClose={activeMatch ? () => setShowMatchPicker(false) : null}
      />
    );
  }

  return (
    <div>
      <div style={styles.matchBar} onClick={() => setShowMatchPicker(true)}>
        <Calendar size={15} color="#D9A544" />
        <div style={{ flex: 1 }}>
          <div style={styles.matchBarLabel}>{activeMatch.label || "Partido"}</div>
          <div style={styles.matchBarMeta}>{fmtDate(activeMatch.date)} · {activeMatch.category}</div>
        </div>
        <div style={styles.changeLink}>Cambiar</div>
      </div>

      {filtered.length === 0 && (
        <EmptyState text={`No hay jugadores en ${activeMatch.category}. Agrégalos en "Mi Equipo".`} />
      )}

      <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
        {filtered.map((p) => {
          const totals = totalsFor(p.id, activeMatch.id);
          const isOpen = expandedId === p.id;
          return (
            <div key={p.id} style={styles.card}>
              <div
                style={{ ...styles.playerRow, cursor: "pointer" }}
                onClick={() => setExpandedId(isOpen ? null : p.id)}
              >
                <div style={styles.avatarSmall}>
                  {p.number ? p.number : p.name.charAt(0).toUpperCase()}
                </div>
                <div style={{ flex: 1 }}>
                  <div style={styles.playerName}>{p.name}</div>
                  <div style={styles.playerMeta}>
                    {FUNDAMENTOS.map((f) => `${f.label[0]} ${totals[f.key].acierto}/${totals[f.key].error}`).join("  ")}
                  </div>
                </div>
                <ChevronRight
                  size={18}
                  color="#7FA0B0"
                  style={{ transform: isOpen ? "rotate(90deg)" : "none", transition: "transform .15s" }}
                />
              </div>

              {isOpen && (
                <div style={{ marginTop: 14 }}>
                  {FUNDAMENTOS.map((f) => {
                    const Icon = f.icon;
                    return (
                      <div key={f.key} style={styles.fundamentoRow}>
                        <div style={styles.fundamentoLabel}>
                          <Icon size={15} color={f.color} />
                          <span>{f.label}</span>
                        </div>
                        <div style={styles.resultBtns}>
                          <button
                            style={{
                              ...styles.resultBtn,
                              borderColor: ACIERTO_COLOR,
                              transform: pulse === `${p.id}-${f.key}-acierto` ? "scale(0.92)" : "scale(1)",
                            }}
                            onClick={() => handleTap(p.id, f.key, "acierto")}
                          >
                            <Check size={13} color={ACIERTO_COLOR} />
                            <span style={{ color: ACIERTO_COLOR }}>{totals[f.key].acierto}</span>
                          </button>
                          <button
                            style={{
                              ...styles.resultBtn,
                              borderColor: ERROR_COLOR,
                              transform: pulse === `${p.id}-${f.key}-error` ? "scale(0.92)" : "scale(1)",
                            }}
                            onClick={() => handleTap(p.id, f.key, "error")}
                          >
                            <X size={13} color={ERROR_COLOR} />
                            <span style={{ color: ERROR_COLOR }}>{totals[f.key].error}</span>
                          </button>
                        </div>
                      </div>
                    );
                  })}
                  <button style={styles.undoBtn} onClick={() => onUndo(p.id, activeMatch.id)}>
                    <Undo2 size={14} /> Deshacer última acción
                  </button>
                </div>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

function MatchPicker({ matches, onCreate, onSelect, onClose }) {
  const [creating, setCreating] = useState(matches.length === 0);
  const [label, setLabel] = useState("");
  const [date, setDate] = useState(todayISO());
  const [category, setCategory] = useState(CATEGORIES[0]);

  const sorted = [...matches].sort((a, b) => (a.date < b.date ? 1 : -1));

  return (
    <div style={styles.overlay}>
      <div style={styles.overlayCard}>
        <div style={styles.overlayHeader}>
          {onClose && (
            <button style={styles.iconBtn} onClick={onClose}>
              <ChevronLeft size={18} color="#7FA0B0" />
            </button>
          )}
          <div style={styles.overlayTitle}>Partido / sesión</div>
        </div>

        {!creating && (
          <>
            <div style={{ maxHeight: 260, overflowY: "auto", marginBottom: 12 }}>
              {sorted.map((m) => (
                <button key={m.id} style={styles.matchOption} onClick={() => onSelect(m.id)}>
                  <div>
                    <div style={styles.matchBarLabel}>{m.label || "Partido"}</div>
                    <div style={styles.matchBarMeta}>{fmtDate(m.date)} · {m.category}</div>
                  </div>
                  <ChevronRight size={16} color="#7FA0B0" />
                </button>
              ))}
              {sorted.length === 0 && (
                <div style={{ ...styles.emptyText, padding: "10px 0" }}>Aún no tienes partidos guardados.</div>
              )}
            </div>
            <button style={styles.primaryBtn} onClick={() => setCreating(true)}>
              <Plus size={16} /> Nuevo partido / sesión
            </button>
          </>
        )}

        {creating && (
          <>
            <input
              style={styles.input}
              placeholder='Nombre (ej. "vs Delfines" o "Entrenamiento")'
              value={label}
              onChange={(e) => setLabel(e.target.value)}
            />
            <input
              style={styles.input}
              type="date"
              value={date}
              onChange={(e) => setDate(e.target.value)}
            />
            <div style={styles.chipsRow}>
              {CATEGORIES.map((c) => (
                <button
                  key={c}
                  onClick={() => setCategory(c)}
                  style={{ ...styles.chip, ...(category === c ? styles.chipActive : {}) }}
                >
                  {c}
                </button>
              ))}
            </div>
            <div style={styles.rowGap}>
              <button
                style={styles.primaryBtn}
                onClick={() => onCreate(label.trim() || "Partido", date, category)}
              >
                <Check size={16} /> Empezar a registrar
              </button>
              {matches.length > 0 && (
                <button style={styles.ghostBtn} onClick={() => setCreating(false)}>
                  Volver
                </button>
              )}
            </div>
          </>
        )}
      </div>
    </div>
  );
}

/* ---------------- Historial Tab ---------------- */

function HistorialTab({ matches, players, totalsFor, onDeleteMatch }) {
  const [openId, setOpenId] = useState(null);
  const [confirmId, setConfirmId] = useState(null);
  const sorted = [...matches].sort((a, b) => (a.date < b.date ? 1 : -1));

  if (sorted.length === 0) {
    return <EmptyState text='Todavía no registras partidos. Ve a "Registrar" para crear el primero.' />;
  }

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
      {sorted.map((m) => {
        const isOpen = openId === m.id;
        const roster = players.filter((p) => p.category === m.category);
        return (
          <div key={m.id} style={styles.card}>
            <div style={styles.playerRow} onClick={() => setOpenId(isOpen ? null : m.id)}>
              <div style={{ ...styles.avatarSmall, borderColor: "#3FB8AE", color: "#3FB8AE" }}>
                <Calendar size={16} />
              </div>
              <div style={{ flex: 1, cursor: "pointer" }}>
                <div style={styles.playerName}>{m.label}</div>
                <div style={styles.playerMeta}>{fmtDate(m.date)} · {m.category}</div>
              </div>
              {confirmId === m.id ? (
                <div style={styles.rowGap}>
                  <button
                    style={styles.dangerBtn}
                    onClick={(e) => {
                      e.stopPropagation();
                      onDeleteMatch(m.id);
                      setConfirmId(null);
                    }}
                  >
                    Eliminar
                  </button>
                  <button
                    style={styles.ghostBtnSmall}
                    onClick={(e) => {
                      e.stopPropagation();
                      setConfirmId(null);
                    }}
                  >
                    <X size={14} />
                  </button>
                </div>
              ) : (
                <button
                  style={styles.iconBtn}
                  onClick={(e) => {
                    e.stopPropagation();
                    setConfirmId(m.id);
                  }}
                >
                  <Trash2 size={16} color="#7FA0B0" />
                </button>
              )}
              <ChevronRight
                size={18}
                color="#7FA0B0"
                style={{ transform: isOpen ? "rotate(90deg)" : "none", transition: "transform .15s" }}
              />
            </div>

            {isOpen && (
              <div style={{ marginTop: 12, display: "flex", flexDirection: "column", gap: 10 }}>
                {roster.map((p) => {
                  const t = totalsFor(p.id, m.id);
                  const total = FUNDAMENTOS.reduce((s, f) => s + t[f.key].acierto + t[f.key].error, 0);
                  if (total === 0) return null;
                  return (
                    <div key={p.id}>
                      <div style={styles.playerMeta}>{p.name}</div>
                      <PlayerBars totals={t} />
                    </div>
                  );
                })}
                {roster.every((p) => {
                  const t = totalsFor(p.id, m.id);
                  return FUNDAMENTOS.reduce((s, f) => s + t[f.key].acierto + t[f.key].error, 0) === 0;
                }) && <div style={styles.emptyText}>Sin registros todavía para este partido.</div>}
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}

/* ---------------- Estadísticas Tab ---------------- */

function EstadisticasTab({ players, totalsFor }) {
  const [category, setCategory] = useState("Todas");
  const [query, setQuery] = useState("");

  const filtered = useMemo(() => {
    let list = players;
    if (category !== "Todas") list = list.filter((p) => p.category === category);
    if (query.trim()) {
      const q = query.toLowerCase();
      list = list.filter((p) => p.name.toLowerCase().includes(q));
    }
    return list
      .map((p) => ({ ...p, totals: totalsFor(p.id) }))
      .sort((a, b) => {
        const sumA = FUNDAMENTOS.reduce((s, f) => s + a.totals[f.key].acierto + a.totals[f.key].error, 0);
        const sumB = FUNDAMENTOS.reduce((s, f) => s + b.totals[f.key].acierto + b.totals[f.key].error, 0);
        return sumB - sumA;
      });
  }, [players, category, query, totalsFor]);

  const teamTotals = useMemo(() => {
    const t = emptyTotals();
    filtered.forEach((p) => {
      FUNDAMENTOS.forEach((f) => {
        t[f.key].acierto += p.totals[f.key].acierto;
        t[f.key].error += p.totals[f.key].error;
      });
    });
    return t;
  }, [filtered]);

  return (
    <div>
      <div style={styles.chipsRow}>
        {["Todas", ...CATEGORIES].map((c) => (
          <button
            key={c}
            onClick={() => setCategory(c)}
            style={{ ...styles.chip, ...(category === c ? styles.chipActive : {}) }}
          >
            {c}
          </button>
        ))}
      </div>

      <div style={styles.searchWrap}>
        <Search size={15} color="#7FA0B0" />
        <input
          style={styles.searchInput}
          placeholder="Buscar jugador/a..."
          value={query}
          onChange={(e) => setQuery(e.target.value)}
        />
      </div>

      <div style={styles.summaryGrid}>
        {FUNDAMENTOS.map((f) => {
          const Icon = f.icon;
          const t = teamTotals[f.key];
          const total = t.acierto + t.error;
          const eff = total ? Math.round((t.acierto / total) * 100) : 0;
          return (
            <div key={f.key} style={{ ...styles.summaryTile, borderColor: f.color }}>
              <Icon size={15} color={f.color} />
              <div style={{ fontSize: 10, color: ACIERTO_COLOR, fontWeight: 700 }}>{t.acierto}✓</div>
              <div style={{ fontSize: 10, color: ERROR_COLOR, fontWeight: 700 }}>{t.error}✕</div>
              <div style={styles.summaryLabel}>{f.label}</div>
              <div style={{ fontSize: 9, color: "#7FA0B0" }}>{eff}% ef.</div>
            </div>
          );
        })}
      </div>

      {filtered.length === 0 && <EmptyState text="No hay estadísticas para mostrar todavía." />}

      <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
        {filtered.map((p) => {
          const total = FUNDAMENTOS.reduce((s, f) => s + p.totals[f.key].acierto + p.totals[f.key].error, 0);
          return (
            <div key={p.id} style={styles.card}>
              <div style={styles.playerRow}>
                <div style={styles.avatarSmall}>
                  {p.number ? p.number : p.name.charAt(0).toUpperCase()}
                </div>
                <div style={{ flex: 1 }}>
                  <div style={styles.playerName}>{p.name}</div>
                  <div style={styles.playerMeta}>{p.category} · {total} acciones</div>
                </div>
              </div>
              <PlayerBars totals={p.totals} />
            </div>
          );
        })}
      </div>
    </div>
  );
}

function PlayerBars({ totals }) {
  return (
    <div style={styles.barsWrap}>
      {FUNDAMENTOS.map((f) => {
        const t = totals[f.key];
        const total = t.acierto + t.error;
        const aciertoPct = total ? (t.acierto / total) * 100 : 0;
        const errorPct = total ? (t.error / total) * 100 : 0;
        return (
          <div key={f.key} style={styles.barRow}>
            <div style={styles.barLabel}>{f.label}</div>
            <div style={styles.barTrack}>
              {total > 0 && (
                <>
                  <div style={{ ...styles.barFillSplit, width: `${aciertoPct}%`, background: ACIERTO_COLOR }} />
                  <div style={{ ...styles.barFillSplit, width: `${errorPct}%`, background: ERROR_COLOR }} />
                </>
              )}
            </div>
            <div style={styles.barVal}>{t.acierto}/{t.error}</div>
          </div>
        );
      })}
    </div>
  );
}

/* ---------------- Shared bits ---------------- */

function CategoryChips({ category, setCategory }) {
  return (
    <div style={styles.chipsRow}>
      {CATEGORIES.map((c) => (
        <button
          key={c}
          onClick={() => setCategory(c)}
          style={{ ...styles.chip, ...(category === c ? styles.chipActive : {}) }}
        >
          {c}
        </button>
      ))}
    </div>
  );
}

function EmptyState({ text }) {
  return (
    <div style={styles.emptyState}>
      <Waves size={26} color="#2B4F5F" />
      <div style={styles.emptyText}>{text}</div>
    </div>
  );
}

function BottomNav({ tab, setTab }) {
  const items = [
    { key: "equipo", label: "Equipo", icon: Users },
    { key: "registrar", label: "Registrar", icon: Zap },
    { key: "historial", label: "Historial", icon: Calendar },
    { key: "estadisticas", label: "Stats", icon: BarChart3 },
  ];
  return (
    <div style={styles.bottomNav}>
      {items.map((it) => {
        const Icon = it.icon;
        const active = tab === it.key;
        return (
          <button
            key={it.key}
            onClick={() => setTab(it.key)}
            style={{ ...styles.navBtn, color: active ? "#D9A544" : "#7FA0B0" }}
          >
            <Icon size={19} strokeWidth={active ? 2.4 : 2} />
            <span style={{ fontSize: 10, marginTop: 3, fontWeight: active ? 700 : 500 }}>
              {it.label}
            </span>
          </button>
        );
      })}
    </div>
  );
}

/* ---------------- Styles ---------------- */

const globalCss = `
  * { box-sizing: border-box; }
  input:focus { outline: 2px solid #3FB8AE; }
  button:focus-visible { outline: 2px solid #D9A544; outline-offset: 2px; }
  button { font-family: inherit; cursor: pointer; }
  ::-webkit-scrollbar { display: none; }
`;

const styles = {
  app: {
    fontFamily: "'Inter', sans-serif",
    background: "#08141F",
    minHeight: "100vh",
    maxWidth: 480,
    margin: "0 auto",
    color: "#F2E9D8",
    display: "flex",
    flexDirection: "column",
    position: "relative",
  },
  loadingScreen: {
    height: "100vh",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    background: "#08141F",
  },
  header: {
    background: "linear-gradient(180deg, #0F2A3A 0%, #08141F 100%)",
    padding: "18px 18px 14px",
    borderBottom: "1px solid #163B4F",
    position: "sticky",
    top: 0,
    zIndex: 10,
  },
  headerRow: { display: "flex", alignItems: "center", gap: 10 },
  medallion: {
    width: 34,
    height: 34,
    borderRadius: "50%",
    background: "linear-gradient(135deg, #E8C877, #D9A544)",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    boxShadow: "0 0 0 2px #08141F, 0 0 0 3px #D9A544",
    flexShrink: 0,
  },
  brand: {
    fontFamily: "'Bebas Neue', sans-serif",
    fontSize: 13,
    letterSpacing: 2,
    color: "#D9A544",
  },
  tabTitle: {
    fontFamily: "'Bebas Neue', sans-serif",
    fontSize: 22,
    letterSpacing: 1,
    color: "#F2E9D8",
  },
  exportBtn: {
    background: "#3FB8AE",
    border: "none",
    borderRadius: 10,
    padding: "9px 10px",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    flexShrink: 0,
  },
  content: {
    flex: 1,
    padding: "16px 16px 90px",
    overflowY: "auto",
  },
  chipsRow: {
    display: "flex",
    gap: 8,
    overflowX: "auto",
    paddingBottom: 4,
    marginBottom: 14,
  },
  chip: {
    flexShrink: 0,
    padding: "8px 14px",
    borderRadius: 20,
    border: "1px solid #2B4F5F",
    background: "#0F2A3A",
    color: "#9FBAC8",
    fontSize: 13,
    fontWeight: 600,
  },
  chipActive: {
    background: "#3FB8AE",
    color: "#08141F",
    border: "1px solid #3FB8AE",
  },
  sectionRow: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "center",
    marginBottom: 12,
  },
  sectionLabel: { fontSize: 13, color: "#7FA0B0", fontWeight: 600 },
  addBtn: {
    display: "flex",
    alignItems: "center",
    gap: 6,
    background: "#D9A544",
    color: "#08141F",
    border: "none",
    borderRadius: 10,
    padding: "8px 12px",
    fontSize: 13,
    fontWeight: 700,
  },
  card: {
    background: "#0F2A3A",
    border: "1px solid #163B4F",
    borderRadius: 14,
    padding: 14,
    marginBottom: 12,
  },
  input: {
    width: "100%",
    background: "#08141F",
    border: "1px solid #2B4F5F",
    borderRadius: 10,
    padding: "10px 12px",
    color: "#F2E9D8",
    fontSize: 14,
    marginBottom: 10,
  },
  rowGap: { display: "flex", gap: 8 },
  primaryBtn: {
    display: "flex",
    alignItems: "center",
    gap: 6,
    justifyContent: "center",
    flex: 1,
    background: "#3FB8AE",
    color: "#08141F",
    border: "none",
    borderRadius: 10,
    padding: "10px 12px",
    fontSize: 13,
    fontWeight: 700,
  },
  ghostBtn: {
    background: "transparent",
    color: "#7FA0B0",
    border: "1px solid #2B4F5F",
    borderRadius: 10,
    padding: "10px 14px",
    fontSize: 13,
    fontWeight: 600,
  },
  ghostBtnSmall: {
    background: "transparent",
    color: "#7FA0B0",
    border: "1px solid #2B4F5F",
    borderRadius: 8,
    padding: "6px 8px",
  },
  dangerBtn: {
    background: "#E2664B",
    color: "#08141F",
    border: "none",
    borderRadius: 8,
    padding: "6px 10px",
    fontSize: 12,
    fontWeight: 700,
  },
  iconBtn: {
    background: "transparent",
    border: "none",
    padding: 6,
  },
  playerRow: { display: "flex", alignItems: "center", gap: 12 },
  avatarSmall: {
    width: 40,
    height: 40,
    borderRadius: "50%",
    background: "#16374B",
    border: "1.5px solid #D9A544",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    fontFamily: "'Bebas Neue', sans-serif",
    fontSize: 15,
    color: "#D9A544",
    flexShrink: 0,
  },
  playerName: { fontSize: 15, fontWeight: 700, color: "#F2E9D8" },
  playerMeta: { fontSize: 12, color: "#7FA0B0", marginTop: 2 },
  fundamentoRow: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    padding: "8px 0",
    borderBottom: "1px solid #163B4F",
  },
  fundamentoLabel: {
    display: "flex",
    alignItems: "center",
    gap: 8,
    fontSize: 13,
    fontWeight: 600,
    color: "#F2E9D8",
  },
  resultBtns: { display: "flex", gap: 8 },
  resultBtn: {
    display: "flex",
    alignItems: "center",
    gap: 5,
    background: "#08141F",
    border: "1.5px solid",
    borderRadius: 9,
    padding: "6px 10px",
    fontSize: 13,
    fontWeight: 700,
    transition: "transform .12s",
  },
  undoBtn: {
    marginTop: 10,
    width: "100%",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    gap: 6,
    background: "transparent",
    border: "1px dashed #2B4F5F",
    color: "#7FA0B0",
    borderRadius: 10,
    padding: "8px 10px",
    fontSize: 12,
    fontWeight: 600,
  },
  matchBar: {
    display: "flex",
    alignItems: "center",
    gap: 10,
    background: "#0F2A3A",
    border: "1px solid #D9A544",
    borderRadius: 12,
    padding: "10px 12px",
    marginBottom: 14,
    cursor: "pointer",
  },
  matchBarLabel: { fontSize: 14, fontWeight: 700, color: "#F2E9D8" },
  matchBarMeta: { fontSize: 11, color: "#7FA0B0", marginTop: 1 },
  changeLink: { fontSize: 12, color: "#D9A544", fontWeight: 700 },
  overlay: {
    position: "absolute",
    inset: 0,
    background: "rgba(8,20,31,0.92)",
    display: "flex",
    alignItems: "flex-start",
    justifyContent: "center",
    padding: "40px 16px",
    zIndex: 20,
  },
  overlayCard: {
    background: "#0F2A3A",
    border: "1px solid #163B4F",
    borderRadius: 16,
    padding: 18,
    width: "100%",
    maxWidth: 420,
  },
  overlayHeader: { display: "flex", alignItems: "center", gap: 8, marginBottom: 14 },
  overlayTitle: {
    fontFamily: "'Bebas Neue', sans-serif",
    fontSize: 20,
    letterSpacing: 1,
    color: "#D9A544",
  },
  matchOption: {
    width: "100%",
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    background: "#08141F",
    border: "1px solid #163B4F",
    borderRadius: 10,
    padding: "10px 12px",
    marginBottom: 8,
    textAlign: "left",
  },
  searchWrap: {
    display: "flex",
    alignItems: "center",
    gap: 8,
    background: "#0F2A3A",
    border: "1px solid #163B4F",
    borderRadius: 10,
    padding: "9px 12px",
    marginBottom: 14,
  },
  searchInput: {
    flex: 1,
    background: "transparent",
    border: "none",
    color: "#F2E9D8",
    fontSize: 14,
  },
  summaryGrid: {
    display: "grid",
    gridTemplateColumns: "repeat(4, 1fr)",
    gap: 6,
    marginBottom: 16,
  },
  summaryTile: {
    background: "#0F2A3A",
    border: "1.5px solid",
    borderRadius: 10,
    padding: "8px 4px",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    gap: 2,
  },
  summaryLabel: { fontSize: 9, color: "#F2E9D8", fontWeight: 700, marginTop: 2 },
  barsWrap: { marginTop: 12, display: "flex", flexDirection: "column", gap: 6 },
  barRow: { display: "flex", alignItems: "center", gap: 8 },
  barLabel: { width: 56, fontSize: 11, color: "#9FBAC8", fontWeight: 600 },
  barTrack: {
    flex: 1,
    height: 8,
    background: "#08141F",
    borderRadius: 4,
    overflow: "hidden",
    display: "flex",
  },
  barFillSplit: { height: "100%", transition: "width .3s" },
  barVal: { width: 34, textAlign: "right", fontSize: 11, fontWeight: 700, color: "#F2E9D8" },
  emptyState: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    gap: 10,
    padding: "40px 20px",
    textAlign: "center",
  },
  emptyText: { fontSize: 13, color: "#7FA0B0", maxWidth: 240 },
  bottomNav: {
    position: "sticky",
    bottom: 0,
    display: "flex",
    background: "#0F2A3A",
    borderTop: "1px solid #163B4F",
    padding: "8px 0 12px",
  },
  navBtn: {
    flex: 1,
    background: "transparent",
    border: "none",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
  },
  toastError: {
    position: "absolute",
    bottom: 80,
    left: 16,
    right: 16,
    background: "#E2664B",
    color: "#08141F",
    padding: "10px 14px",
    borderRadius: 10,
    fontSize: 13,
    fontWeight: 600,
    textAlign: "center",
    zIndex: 30,
  },
};
