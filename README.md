# Latam Market Tracker

Dashboard comercial para el seguimiento de mercados, clientes y proyectos en Latinoamérica. Sistema independiente con su propio Supabase, backend en Render y repositorio Git.

---

## Stack

| Capa       | Tecnología                            |
|------------|---------------------------------------|
| Frontend   | HTML + D3.js v7 + TopoJSON v3         |
| Backend    | Node.js + Express                     |
| Base datos | PostgreSQL via Supabase                |
| Hosting    | Render (Free tier)                    |

---

## Puesta en marcha desde cero

### 1. Crear proyecto en Supabase

1. Ve a [supabase.com](https://supabase.com) → New project
2. Anota la región (preferentemente `us-east-1` para menor latencia desde Render)
3. Una vez creado, ve a **Settings → Database → Connection string → Transaction pooler**
4. Copia la URL (puerto `6543`) — la usarás como `DATABASE_URL`

### 2. Ejecutar el schema SQL

En Supabase → **SQL Editor → New query**, ejecuta en orden:

```
sql/01_schema.sql   ← Crea todas las tablas
sql/02_seed.sql     ← Países + usuario admin inicial
```

> ⚠️ Después del primer login, cambia la contraseña del admin desde el propio dashboard.

### 3. Subir a GitHub

```bash
git init
git add .
git commit -m "Initial commit — Latam Market Tracker"
git remote add origin https://github.com/TU_USUARIO/latam-market-tracker.git
git push -u origin main
```

### 4. Desplegar en Render

1. [render.com](https://render.com) → New → Web Service → conecta el repo `latam-market-tracker`
2. **Runtime**: Node
3. **Build command**: `npm install`
4. **Start command**: `node server.js`
5. En **Environment**, añade las variables:

| Variable      | Valor                                        |
|---------------|----------------------------------------------|
| `DATABASE_URL`| URL del Transaction Pooler de Supabase (6543)|
| `JWT_SECRET`  | Cadena aleatoria larga (ver abajo)           |
| `SYNC_API_KEY`| Otra cadena aleatoria (para sync CRM)        |

Generar valores seguros:
```bash
node -e "console.log(require('crypto').randomBytes(48).toString('hex'))"
```

6. Deploy → espera ~2 min → abre la URL de Render → verás el login

---

## Migración desde RegionMap / Supabase antiguo

Si tienes datos en el Supabase anterior:

1. **Exportar** desde el Supabase antiguo:
   ```
   sql/03_migrate_export.sql
   ```
   Ejecuta cada `\copy` con `psql` o descarga CSVs desde Supabase Table Editor.

2. **Importar** en el nuevo Supabase:
   ```
   sql/04_migrate_import.sql
   ```
   Ejecuta con `psql` apuntando al nuevo proyecto.

---

## Estructura del proyecto

```
latam-market-tracker/
├── server.js              # Entry point Express
├── db.js                  # Pool PostgreSQL (Supabase pooler)
├── .env.example           # Variables de entorno necesarias
├── middleware/
│   └── auth.js            # JWT verify + requireRole
├── routes/
│   ├── auth.js            # Login, /me, gestión de usuarios
│   ├── countries.js       # Datos país, segmentos, competidores
│   ├── clients.js         # CRUD clientes + snapshots
│   ├── projects.js        # CRUD proyectos + snapshots + by-country
│   ├── objectives.js      # Objetivos anuales + ventas mensuales
│   └── activities.js      # Visitas y actividades por cliente
├── public/
│   └── index.html         # SPA: Mapa D3 + Objetivos + Mercado + Clientes + Proyectos
└── sql/
    ├── 01_schema.sql       # Schema completo (ejecutar primero)
    ├── 02_seed.sql         # Países + usuario admin
    ├── 03_migrate_export.sql  # Exportar desde Supabase antiguo
    └── 04_migrate_import.sql  # Importar en nuevo Supabase
```

---

## Endpoints principales

| Método | Ruta                          | Descripción                          |
|--------|-------------------------------|--------------------------------------|
| POST   | `/api/auth/login`             | Login → JWT (8h)                     |
| GET    | `/api/auth/me`                | Usuario actual                       |
| GET    | `/api/countries`              | Lista países con último snapshot     |
| GET    | `/api/clients`                | Clientes (filtro por país/tipo)      |
| GET    | `/api/projects`               | Proyectos con fase actual            |
| GET    | `/api/projects/by-country`    | Resumen proyectos agrupado por país  |
| GET    | `/api/objectives/summary`     | KPIs globales del año               |
| POST   | `/api/objectives/sales`       | Registrar ventas del mes             |
| POST   | `/api/activities`             | Registrar visita/actividad cliente   |
| GET    | `/health`                     | Health check                         |

---

## Roles de usuario

| Rol      | Permisos                                      |
|----------|-----------------------------------------------|
| `admin`  | Todo (incluye gestión de usuarios y audit)    |
| `editor` | Crear y editar datos, no borrar ni usuarios   |
| `viewer` | Solo lectura                                  |

---

## Objetivos comerciales configurados

| Año  | Target USD  |
|------|-------------|
| 2026 | Año de transición ($0 target) |
| 2027 | $900,000    |
| 2028 | $1,750,000  |

Para modificarlos, edita `routes/objectives.js` → constante `ANNUAL_TARGETS`.
