# Confronta migrated to Angular + ASP.NET Core

This package converts your desktop/WinUI codebase into a web-first structure that matches the CV story more closely:

- **Frontend:** Angular 21 standalone app
- **Backend:** ASP.NET Core Web API on **.NET 10**
- **Business logic preserved:** original parsing/comparison logic is reused from `SUAEmisiones.Logica` and `SUAEmisiones.Entidades`

## What is included

### Backend
- `Quri.Api`
  - `POST /api/sua/parse` -> receives one `.SUA` file
  - `POST /api/emisiones/parse` -> receives one `.xls` emissions file
  - `POST /api/comparativo` -> compares the parsed data already loaded by the frontend
- Original projects copied in:
  - `SUAEmisiones.Entidades`
  - `SUAEmisiones.Logica`

### Frontend
- Angular pages for:
  - SUA
  - Emisiones
  - Comparativo
- Generic table renderer so you can view all returned properties without manually wiring every column first

## Important note
This is a **migration starter** and not a final production rewrite. The parsing/comparison core is already wired; what remains is polishing:

- authentication if needed
- Excel export endpoints for Emisiones/Comparativo
- better typed Angular interfaces per entity
- validations, paging, filters, and user feedback
- deployment configuration

## Recommended setup

### Backend
1. Install **.NET 10 SDK**.
2. Open `backend/QURI.Web.sln` in Visual Studio 2026 or VS Code.
3. Set `Quri.Api` as startup project.
4. Run the API.

### Frontend
1. Install Node.js compatible with Angular 21.
2. In `/frontend` run:
   - `npm install`
   - `npm start`
3. Update the API URL in `src/app/core/api.service.ts` if your ASP.NET port changes.

## Why these versions
- Angular 21 is the latest stable Angular release according to the official Angular release docs. citeturn654436search0turn654436search8
- .NET 10 is a currently supported LTS release, and Microsoft lists it as supported until November 2028. citeturn654436search1turn654436search15

## Suggested GitHub structure

```
Confronta/
  backend/
  frontend/
  README.md
```

## CV-safe wording
You can describe it like this:

> Migrated a desktop payroll reconciliation tool into a web architecture using Angular for the frontend and ASP.NET Core for the backend, reusing business rules for SUA/Emisiones parsing, comparison workflows, and audit-oriented reporting.
