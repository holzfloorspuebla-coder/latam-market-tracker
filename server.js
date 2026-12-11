// server.js — Latam Market Tracker API
require("dotenv").config();
const express = require("express");
const cors    = require("cors");
const path    = require("path");

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static(path.join(__dirname, "public")));

// ── API routes ────────────────────────────────────────────────────────────
app.use("/api/auth",         require("./routes/auth"));
app.use("/api/countries",    require("./routes/countries"));
app.use("/api/clients",      require("./routes/clients"));
app.use("/api/projects",     require("./routes/projects"));
app.use("/api/objectives",   require("./routes/objectives"));
app.use("/api/activities",   require("./routes/activities"));
app.use("/api/competitors",  require("./routes/competitors"));
app.use("/api/market",       require("./routes/market"));
app.use("/api/crm",          require("./routes/crm"));
app.use("/api/companies",    require("./routes/companies"));
app.use("/api/contacts",     require("./routes/contacts"));
// BBL Reports
app.use("/api/opportunities",require("./routes/opportunities"));
app.use("/api/profiles",     require("./routes/profiles"));
app.use("/api/meetings",     require("./routes/meetings"));
// Activity log (resumen semanal)
app.use("/api/activity",     require("./routes/activity"));
// Kanban: cambio de fase del pipeline (solo pipeline_stage)
app.use("/api/pipeline",     require("./routes/pipeline"));
// Excel: exportar / importar el CRM (formato Leads-Latin.xlsx)
app.use("/api/excel",        require("./routes/excel-sync"));
// Encuesta de antecedentes + Excel BBL (encuesta, actas, resumen)
app.use("/api/survey",       require("./routes/survey"));

// ── Audit log (admin only) ────────────────────────────────────────────────
const { requireAuth, requireRole } = require("./middleware/auth");
const db = require("./db");

app.get("/api/audit", requireAuth, requireRole("admin"), async (req, res) => {
  const rows = await db.q(
    `SELECT al.*, u.username FROM audit_log al
     LEFT JOIN users u ON u.id = al.user_id
     ORDER BY al.created_at DESC LIMIT 200`
  );
  res.json(rows);
});

// ── Health check ──────────────────────────────────────────────────────────
app.get("/health", (req, res) => res.json({ status: "ok", app: "latam-market-tracker" }));

// ── Frontend (SPA) ────────────────────────────────────────────────────────
app.get("*", (req, res) => {
  res.sendFile(path.join(__dirname, "public", "index.html"));
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`✅ Latam Market Tracker en http://localhost:${PORT}`);
  console.log(`   Base de datos: ${process.env.DATABASE_URL ? "Supabase ✓" : "⚠️  DATABASE_URL no configurado"}`);
});
