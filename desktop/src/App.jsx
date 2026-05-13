import { useCallback, useEffect, useMemo, useState } from "react";

const DEFAULT_API = "http://127.0.0.1:4000";

function getApiBase() {
  return localStorage.getItem("apiBase") || DEFAULT_API;
}

async function api(path, opts = {}) {
  const base = getApiBase().replace(/\/$/, "");
  const headers = { ...(opts.headers || {}) };
  if (!(opts.body instanceof FormData)) {
    headers["Content-Type"] = "application/json";
  }
  const token = localStorage.getItem("token");
  if (token) headers["Authorization"] = `Bearer ${token}`;
  const res = await fetch(`${base}/api${path}`, { ...opts, headers });
  const ct = res.headers.get("content-type") || "";
  if (!res.ok) {
    let msg = res.statusText;
    try {
      if (ct.includes("json")) {
        const j = await res.json();
        if (j.error) msg = j.error;
      }
    } catch {
      /* ignore */
    }
    throw new Error(msg);
  }
  if (ct.includes("application/json")) return res.json();
  return res.blob();
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

const emptyForm = {
  nombre: "",
  carnet: "",
  celular: "",
  carrera: "",
  fecha: "",
  pago: "",
  mesQuePago: "",
  mesQueDebe: "",
  observacion: "",
  beca: "",
};

export default function App() {
  const [apiBase, setApiBase] = useState(getApiBase);
  const [token, setToken] = useState(() => localStorage.getItem("token"));
  const [user, setUser] = useState(null);
  const [loginUser, setLoginUser] = useState("");
  const [loginPass, setLoginPass] = useState("");
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState("");
  const [students, setStudents] = useState([]);
  const [form, setForm] = useState(emptyForm);
  const [editId, setEditId] = useState(null);
  const [editForm, setEditForm] = useState(null);

  const isAdmin = user?.role === "ADMIN";

  const loadStudents = useCallback(async () => {
    if (!token) return;
    setBusy(true);
    setMsg("");
    try {
      const list = await api("/students/");
      setStudents(list);
    } catch (e) {
      setMsg(e.message);
    } finally {
      setBusy(false);
    }
  }, [token]);

  useEffect(() => {
    if (!token) {
      setUser(null);
      return;
    }
    (async () => {
      try {
        const me = await api("/auth/me");
        setUser(me);
        loadStudents();
      } catch {
        localStorage.removeItem("token");
        setToken(null);
      }
    })();
  }, [token, loadStudents]);

  const saveApiBase = () => {
    localStorage.setItem("apiBase", apiBase.trim() || DEFAULT_API);
    setApiBase(getApiBase());
    setMsg("URL del servidor guardada.");
  };

  const handleLogin = async (e) => {
    e.preventDefault();
    setBusy(true);
    setMsg("");
    try {
      const data = await api("/auth/login", {
        method: "POST",
        body: JSON.stringify({ username: loginUser, password: loginPass }),
      });
      localStorage.setItem("token", data.token);
      setToken(data.token);
      setUser(data.user);
      setLoginPass("");
    } catch (err) {
      setMsg(err.message);
    } finally {
      setBusy(false);
    }
  };

  const logout = () => {
    localStorage.removeItem("token");
    setToken(null);
    setUser(null);
    setStudents([]);
  };

  const submitStudent = async (e) => {
    e.preventDefault();
    if (!form.nombre.trim()) {
      setMsg("El nombre es obligatorio.");
      return;
    }
    setBusy(true);
    setMsg("");
    try {
      await api("/students/", {
        method: "POST",
        body: JSON.stringify({
          ...form,
          fecha: form.fecha || null,
        }),
      });
      setForm(emptyForm);
      await loadStudents();
      setMsg("Estudiante registrado.");
    } catch (err) {
      setMsg(err.message);
    } finally {
      setBusy(false);
    }
  };

  const exportExcel = async () => {
    setBusy(true);
    setMsg("");
    try {
      const base = getApiBase().replace(/\/$/, "");
      const headers = { Authorization: `Bearer ${localStorage.getItem("token")}` };
      const res = await fetch(`${base}/api/students/export.xlsx`, { headers });
      if (!res.ok) throw new Error("No se pudo exportar");
      const blob = await res.blob();
      downloadBlob(blob, "estudiantes.xlsx");
    } catch (e) {
      setMsg(e.message);
    } finally {
      setBusy(false);
    }
  };

  const exportStyled = async (file) => {
    if (!file) {
      setMsg("Seleccione un Excel de referencia para copiar estilos y columnas.");
      return;
    }
    setBusy(true);
    setMsg("");
    try {
      const base = getApiBase().replace(/\/$/, "");
      const fd = new FormData();
      fd.append("template", file);
      const res = await fetch(`${base}/api/students/export-styled`, {
        method: "POST",
        headers: { Authorization: `Bearer ${localStorage.getItem("token")}` },
        body: fd,
      });
      if (!res.ok) {
        const t = await res.text();
        throw new Error(t || "Error al exportar con estilos");
      }
      const blob = await res.blob();
      downloadBlob(blob, "estudiantes_con_estilos.xlsx");
    } catch (e) {
      setMsg(e.message);
    } finally {
      setBusy(false);
    }
  };

  const importExcel = async (file) => {
    if (!file) return;
    setBusy(true);
    setMsg("");
    try {
      const base = getApiBase().replace(/\/$/, "");
      const fd = new FormData();
      fd.append("file", file);
      const res = await fetch(`${base}/api/students/import`, {
        method: "POST",
        headers: { Authorization: `Bearer ${localStorage.getItem("token")}` },
        body: fd,
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.error || "Importación fallida");
      await loadStudents();
      const extra = data.errors?.length ? ` Advertencias: ${data.errors.slice(0, 5).join(" | ")}` : "";
      setMsg(`Importados: ${data.created} de ${data.total}.${extra}`);
    } catch (e) {
      setMsg(e.message);
    } finally {
      setBusy(false);
    }
  };

  const openEdit = (s) => {
    setEditId(s.id);
    setEditForm({
      nombre: s.nombre,
      carnet: s.carnet,
      celular: s.celular,
      carrera: s.carrera,
      fecha: s.fecha ? s.fecha.slice(0, 10) : "",
      pago: s.pago,
      mesQuePago: s.mesQuePago,
      mesQueDebe: s.mesQueDebe,
      observacion: s.observacion,
      beca: s.beca,
      numero: String(s.numero),
    });
  };

  const saveEdit = async () => {
    if (!editForm) return;
    setBusy(true);
    setMsg("");
    try {
      const body = {
        nombre: editForm.nombre,
        carnet: editForm.carnet,
        celular: editForm.celular,
        carrera: editForm.carrera,
        fecha: editForm.fecha || null,
        pago: editForm.pago,
        mesQuePago: editForm.mesQuePago,
        mesQueDebe: editForm.mesQueDebe,
        observacion: editForm.observacion,
        beca: editForm.beca,
      };
      if (isAdmin) {
        const n = parseInt(editForm.numero, 10);
        if (!isNaN(n)) body.numero = n;
      }
      await api(`/students/${editId}`, { method: "PATCH", body: JSON.stringify(body) });
      setEditId(null);
      setEditForm(null);
      await loadStudents();
      setMsg("Cambios guardados.");
    } catch (e) {
      setMsg(e.message);
    } finally {
      setBusy(false);
    }
  };

  const deleteStudent = async (id) => {
    if (!confirm("¿Eliminar este estudiante? Solo el administrador puede hacerlo.")) return;
    setBusy(true);
    setMsg("");
    try {
      await api(`/students/${id}`, { method: "DELETE" });
      await loadStudents();
      setMsg("Registro eliminado.");
    } catch (e) {
      setMsg(e.message);
    } finally {
      setBusy(false);
    }
  };

  const styles = useMemo(
    () => ({
      page: {
        fontFamily: "'Segoe UI', system-ui, sans-serif",
        margin: 0,
        minHeight: "100vh",
        background: "#0f172a",
        color: "#e2e8f0",
      },
      card: {
        maxWidth: 1200,
        margin: "0 auto",
        padding: "24px 20px 48px",
      },
      panel: {
        background: "#1e293b",
        borderRadius: 12,
        padding: 20,
        marginBottom: 20,
        border: "1px solid #334155",
      },
      h1: { margin: "0 0 8px", fontSize: 26, color: "#f8fafc" },
      sub: { margin: 0, color: "#94a3b8", fontSize: 14 },
      row: { display: "flex", flexWrap: "wrap", gap: 12, alignItems: "flex-end" },
      label: { display: "flex", flexDirection: "column", gap: 6, fontSize: 13, color: "#cbd5e1" },
      input: {
        padding: "10px 12px",
        borderRadius: 8,
        border: "1px solid #475569",
        background: "#0f172a",
        color: "#f1f5f9",
        minWidth: 160,
      },
      btn: {
        padding: "10px 18px",
        borderRadius: 8,
        border: "none",
        cursor: busy ? "wait" : "pointer",
        fontWeight: 600,
        background: "#2563eb",
        color: "#fff",
      },
      btnGhost: {
        padding: "10px 14px",
        borderRadius: 8,
        border: "1px solid #475569",
        cursor: "pointer",
        background: "transparent",
        color: "#e2e8f0",
      },
      btnDanger: {
        padding: "6px 10px",
        borderRadius: 6,
        border: "none",
        cursor: "pointer",
        background: "#b91c1c",
        color: "#fff",
        fontSize: 12,
      },
      tableWrap: { overflowX: "auto", borderRadius: 10, border: "1px solid #334155" },
      table: { width: "100%", borderCollapse: "collapse", fontSize: 13 },
      th: {
        textAlign: "left",
        padding: "10px 8px",
        background: "#0f172a",
        color: "#94a3b8",
        borderBottom: "1px solid #334155",
        whiteSpace: "nowrap",
      },
      td: { padding: "8px", borderBottom: "1px solid #334155", verticalAlign: "top" },
      badge: {
        display: "inline-block",
        padding: "2px 8px",
        borderRadius: 999,
        fontSize: 11,
        background: isAdmin ? "#7c3aed" : "#0369a1",
        color: "#fff",
      },
    }),
    [busy, isAdmin]
  );

  const msgStyle = {
    marginTop: 12,
    padding: 12,
    borderRadius: 8,
    fontSize: 14,
    color: "#f8fafc",
    background: /Importados|registrado|guardad|eliminad|URL del servidor/i.test(msg || "")
      ? "#14532d"
      : "#7f1d1d",
  };

  if (!token) {
    return (
      <div style={styles.page}>
        <div style={styles.card}>
          <h1 style={styles.h1}>Registro de estudiantes</h1>
          <p style={styles.sub}>Aplicación de escritorio. Requiere conexión al servidor de la institución.</p>
          <div style={{ ...styles.panel, marginTop: 24 }}>
            <h2 style={{ marginTop: 0, fontSize: 18 }}>URL del servidor API</h2>
            <div style={styles.row}>
              <label style={styles.label}>
                Base URL
                <input
                  style={{ ...styles.input, minWidth: 280 }}
                  value={apiBase}
                  onChange={(e) => setApiBase(e.target.value)}
                  placeholder="http://IP-DEL-SERVIDOR:4000"
                />
              </label>
              <button type="button" style={styles.btn} onClick={saveApiBase}>
                Guardar URL
              </button>
            </div>
            <p style={{ color: "#94a3b8", fontSize: 13, marginBottom: 0 }}>
              En la oficina central debe ejecutarse el servidor (carpeta server). Los equipos remotos escriben la IP o nombre de ese equipo con el puerto 4000.
            </p>
          </div>
          <div style={styles.panel}>
            <h2 style={{ marginTop: 0, fontSize: 18 }}>Iniciar sesión</h2>
            <form onSubmit={handleLogin} style={{ ...styles.row, alignItems: "flex-end" }}>
              <label style={styles.label}>
                Usuario
                <input style={styles.input} value={loginUser} onChange={(e) => setLoginUser(e.target.value)} autoComplete="username" />
              </label>
              <label style={styles.label}>
                Contraseña
                <input
                  style={styles.input}
                  type="password"
                  value={loginPass}
                  onChange={(e) => setLoginPass(e.target.value)}
                  autoComplete="current-password"
                />
              </label>
              <button type="submit" style={styles.btn} disabled={busy}>
                Entrar
              </button>
            </form>
            {msg ? <div style={msgStyle}>{msg}</div> : null}
          </div>
        </div>
      </div>
    );
  }

  return (
    <div style={styles.page}>
      <div style={styles.card}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 12 }}>
          <div>
            <h1 style={styles.h1}>Registro de estudiantes</h1>
            <p style={styles.sub}>
              Sesión: <strong>{user?.username}</strong> <span style={styles.badge}>{user?.role}</span>
            </p>
          </div>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
            <button type="button" style={styles.btnGhost} onClick={loadStudents} disabled={busy}>
              Actualizar lista
            </button>
            <button type="button" style={styles.btnGhost} onClick={logout}>
              Salir
            </button>
          </div>
        </div>

        <div style={{ ...styles.panel, marginTop: 16 }}>
          <h2 style={{ marginTop: 0, fontSize: 17 }}>Excel</h2>
          <div style={{ ...styles.row, alignItems: "center" }}>
            <button type="button" style={styles.btn} onClick={exportExcel} disabled={busy}>
              Descargar Excel (.xlsx)
            </button>
            <label style={{ ...styles.btnGhost, cursor: busy ? "wait" : "pointer" }}>
              Importar desde Excel
              <input
                type="file"
                accept=".xlsx,.xlsm"
                hidden
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  e.target.value = "";
                  if (f) importExcel(f);
                }}
              />
            </label>
            <label style={{ ...styles.btnGhost, cursor: busy ? "wait" : "pointer" }}>
              Exportar copiando estilos de un Excel
              <input
                type="file"
                accept=".xlsx,.xlsm"
                hidden
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  e.target.value = "";
                  if (f) exportStyled(f);
                }}
              />
            </label>
          </div>
          <p style={{ color: "#94a3b8", fontSize: 13, marginBottom: 0 }}>
            La importación reconoce encabezados en español (Nombre, Carnet, Carrera, etc.). Para conservar colores, bordes y anchos de su plantilla, use &quot;Exportar copiando estilos&quot; eligiendo el mismo archivo Excel modelo.
          </p>
        </div>

        <div style={styles.panel}>
          <h2 style={{ marginTop: 0, fontSize: 17 }}>Nuevo estudiante</h2>
          <form onSubmit={submitStudent}>
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(auto-fill, minmax(180px, 1fr))",
                gap: 12,
              }}
            >
              {[
                ["nombre", "Nombre *"],
                ["carnet", "Carnet"],
                ["celular", "Celular"],
                ["carrera", "Carrera"],
                ["fecha", "Fecha", "date"],
                ["pago", "Pago"],
                ["mesQuePago", "Mes que pagó"],
                ["mesQueDebe", "Mes que debe"],
                ["observacion", "Observación"],
                ["beca", "Beca"],
              ].map(([key, label, type]) => (
                <label key={key} style={styles.label}>
                  {label}
                  <input
                    style={styles.input}
                    type={type || "text"}
                    value={form[key]}
                    onChange={(e) => setForm({ ...form, [key]: e.target.value })}
                    required={key === "nombre"}
                  />
                </label>
              ))}
            </div>
            <p style={{ color: "#94a3b8", fontSize: 12 }}>El número de registro se asigna solo al guardar.</p>
            <button type="submit" style={{ ...styles.btn, marginTop: 8 }} disabled={busy}>
              Guardar estudiante
            </button>
          </form>
        </div>

        <div style={styles.panel}>
          <h2 style={{ marginTop: 0, fontSize: 17 }}>Listado</h2>
          <div style={styles.tableWrap}>
            <table style={styles.table}>
              <thead>
                <tr>
                  <th style={styles.th}>Nº</th>
                  <th style={styles.th}>Nombre</th>
                  <th style={styles.th}>Carnet</th>
                  <th style={styles.th}>Celular</th>
                  <th style={styles.th}>Carrera</th>
                  <th style={styles.th}>Fecha</th>
                  <th style={styles.th}>Pago</th>
                  <th style={styles.th}>Mes pagó</th>
                  <th style={styles.th}>Mes debe</th>
                  <th style={styles.th}>Obs.</th>
                  <th style={styles.th}>Beca</th>
                  <th style={styles.th}>Usuario</th>
                  <th style={styles.th}>Acciones</th>
                </tr>
              </thead>
              <tbody>
                {students.map((s) => (
                  <tr key={s.id}>
                    <td style={styles.td}>{s.numero}</td>
                    <td style={styles.td}>{s.nombre}</td>
                    <td style={styles.td}>{s.carnet}</td>
                    <td style={styles.td}>{s.celular}</td>
                    <td style={styles.td}>{s.carrera}</td>
                    <td style={styles.td}>{s.fecha ? s.fecha.slice(0, 10) : ""}</td>
                    <td style={styles.td}>{s.pago}</td>
                    <td style={styles.td}>{s.mesQuePago}</td>
                    <td style={styles.td}>{s.mesQueDebe}</td>
                    <td style={styles.td}>{s.observacion}</td>
                    <td style={styles.td}>{s.beca}</td>
                    <td style={styles.td}>{s.createdBy?.username || ""}</td>
                    <td style={styles.td}>
                      <button type="button" style={{ ...styles.btnDanger, background: "#1d4ed8" }} onClick={() => openEdit(s)}>
                        Editar
                      </button>{" "}
                      {isAdmin ? (
                        <button type="button" style={styles.btnDanger} onClick={() => deleteStudent(s.id)}>
                          Eliminar
                        </button>
                      ) : null}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>

        {msg ? <div style={msgStyle}>{msg}</div> : null}
      </div>

      {editForm ? (
        <div
          style={{
            position: "fixed",
            inset: 0,
            background: "rgba(0,0,0,0.6)",
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            padding: 16,
            zIndex: 50,
          }}
        >
          <div style={{ ...styles.panel, maxWidth: 720, width: "100%", maxHeight: "90vh", overflowY: "auto" }}>
            <h2 style={{ marginTop: 0 }}>Editar estudiante</h2>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(200px,1fr))", gap: 12 }}>
              {isAdmin ? (
                <label style={styles.label}>
                  Número (solo admin)
                  <input style={styles.input} value={editForm.numero} onChange={(e) => setEditForm({ ...editForm, numero: e.target.value })} />
                </label>
              ) : null}
              <label style={styles.label}>
                Nombre
                <input style={styles.input} value={editForm.nombre} onChange={(e) => setEditForm({ ...editForm, nombre: e.target.value })} />
              </label>
              <label style={styles.label}>
                Carnet
                <input style={styles.input} value={editForm.carnet} onChange={(e) => setEditForm({ ...editForm, carnet: e.target.value })} />
              </label>
              <label style={styles.label}>
                Celular
                <input style={styles.input} value={editForm.celular} onChange={(e) => setEditForm({ ...editForm, celular: e.target.value })} />
              </label>
              <label style={styles.label}>
                Carrera
                <input style={styles.input} value={editForm.carrera} onChange={(e) => setEditForm({ ...editForm, carrera: e.target.value })} />
              </label>
              <label style={styles.label}>
                Fecha
                <input style={styles.input} type="date" value={editForm.fecha} onChange={(e) => setEditForm({ ...editForm, fecha: e.target.value })} />
              </label>
              <label style={styles.label}>
                Pago
                <input style={styles.input} value={editForm.pago} onChange={(e) => setEditForm({ ...editForm, pago: e.target.value })} />
              </label>
              <label style={styles.label}>
                Mes que pagó
                <input style={styles.input} value={editForm.mesQuePago} onChange={(e) => setEditForm({ ...editForm, mesQuePago: e.target.value })} />
              </label>
              <label style={styles.label}>
                Mes que debe
                <input style={styles.input} value={editForm.mesQueDebe} onChange={(e) => setEditForm({ ...editForm, mesQueDebe: e.target.value })} />
              </label>
              <label style={{ ...styles.label, gridColumn: "1 / -1" }}>
                Observación
                <input style={styles.input} value={editForm.observacion} onChange={(e) => setEditForm({ ...editForm, observacion: e.target.value })} />
              </label>
              <label style={styles.label}>
                Beca
                <input style={styles.input} value={editForm.beca} onChange={(e) => setEditForm({ ...editForm, beca: e.target.value })} />
              </label>
            </div>
            <div style={{ display: "flex", gap: 8, marginTop: 16 }}>
              <button type="button" style={styles.btn} onClick={saveEdit} disabled={busy}>
                Guardar
              </button>
              <button
                type="button"
                style={styles.btnGhost}
                onClick={() => {
                  setEditId(null);
                  setEditForm(null);
                }}
              >
                Cancelar
              </button>
            </div>
          </div>
        </div>
      ) : null}
    </div>
  );
}
