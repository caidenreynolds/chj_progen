# Product Requirements Document (PRD)
## IO, Cause & Effect (C&E), and PLC Routine Generation Platform

**Version:** 1.0  
**Status:** Approved for Implementation  
**Author:** Caiden Reynolds

---

## 1. Product Summary

This application is a **web-first industrial engineering tool** used to define PLC hardware, IO points, tags, control objects, and interlocks using a **Cause & Effect (C&E)** structure as the organizing principle.

The system acts as the **single source of truth** for:
- PLC hardware structure (PLCs, racks, slots, modules, channels)
- IO tags and properties
- Control objects (valves, motors, drives, PIDs)
- Interlocks represented visually as a C&E matrix

The application **does not create PLC logic**.
It **invokes existing code** to generate:
- PLC routines (`.L5X`)
- FactoryTalk View SE alarm import files
- FactoryTalk View ME alarm import files

All data is stored in a **central PostgreSQL database** hosted on an unRAID server. Users must be connected at all times to ensure synchronization.

---

## 2. Goals

### Primary Goals
- Replace fragmented IO lists, tags, and C&E spreadsheets with a normalized data model
- Enforce accurate PLC addressing via card-aware reference templates
- Use C&E as the authoritative representation of interlocks
- Generate documentation and PLC/HMI import files deterministically
- Support structured export/import for offline editing

### Non-Goals (v1)
- Live PLC communication
- Ladder logic authoring
- Runtime HMI creation
- Alarm logic evaluation

---

## 3. Target Users

- Controls Engineers / System Integrators
- Internal Developer / Admin

---

## 4. Core Concepts

| Concept | Description |
|------|------------|
| Project | A complete control system |
| PLC | A controller instance |
| Rack | Local or remote IO rack with PLC-legal name |
| Slot | Physical module location |
| Channel | IO point on a module |
| Tag | Named signal tied to channel or logic |
| Object | Logical equipment (valve, motor, drive, PID) |
| Interlock | Cause → Effect rule |
| C&E Matrix | Visual representation of all interlocks |

---

## 5. Scope & Releases

### MVP (v1)
- Hardware modeling (PLC → rack → slot → channel)
- Card catalog with addressing templates
- IO tags and properties
- Control objects
- Interlocks + C&E matrix
- Excel exports
- Invocation of existing PLC and HMI generation code

### Future (v2+)
- Siemens / CLICK support
- Desktop builds (Flutter)
- Revision history
- Object templates
- Role-based access

---

## 6. Functional Requirements

### 6.1 Hardware Modeling
- PLC → Rack → Slot → Channel hierarchy
- Rack names must be PLC-legal (letters, numbers, underscores only)
- Slot assignment auto-creates channels based on module type

### 6.2 Card Catalog (Admin-Managed)
Each catalog entry defines:
- Vendor
- Module part number
- Module category (CPU, DI, DO, AI, AO, Network)
- Channel count
- Address reference templates (no hard-coded addressing)

### 6.3 IO Tags & Properties

**Inputs**
- Tag name and description required
- Analog inputs auto-create Min / Max / LoLo / Lo / Hi / HiHi
- Discrete inputs define energized and de-energized meaning

**Outputs**
- Tag name optional
- Channels may remain labeled "Spare" until assigned

### 6.4 Objects
Supported types:
- 2-state valve
- Analog valve
- Motor
- Drive
- PID

Objects:
- Have PLC-legal tag name and description
- Map properties to tags or IO channels
- May claim spare DO/AO channels (label updates accordingly)

### 6.5 Interlocks & Cause & Effect

**Single Source of Truth Rule**
- Interlocks are stored as normalized records
- C&E matrix is a visualization only
- No orphan interlocks or orphan matrix entries allowed

**Causes**
- Discrete: Energized / De-energized / Alarm
- Analog: HiHi / Hi / Lo / LoLo / Range / Custom compare

**Effects**
- Valve: Open / Close
- Motor: Start / Stop
- Drive / Analog Valve: Enable / Setpoint

### 6.6 Excel Exports

1. C&E Matrix
2. Project Workbook (6 sheets: DI, AI, DO, AO, Rack Structure, Objects)
3. Full Import / Export Workbook with validation

### 6.7 FactoryTalk View SE / ME Alarm Generation (Existing Code Only)
- Alarm logic already exists and must not be reimplemented
- User triggers generation via UI
- System invokes existing generator and provides import files

### 6.8 PLC Routine Generation (.L5X) (Existing Code Only)

**Explicit Scope Statement**
- PLC routine generation logic already exists
- The application only orchestrates execution

User selects:
- Flavor (ZiaTech / RCG)
- Generate ALL or selected routine groups

System validates data, invokes generator, and provides `.L5X` files

### 6.9 Explicit Non-Responsibilities
The application SHALL NOT:
- Implement PLC logic
- Evaluate alarms
- Modify generated files

---

## 7. Build Order (Mandatory)

### Phase 1: Core Data Model & Database
- Schema
- Migrations
- Catalog seeding

### Phase 2: Hardware Editor
- PLCs
- Racks
- Slots
- Channels

### Phase 3: Tags & IO Management
- Tag browsers
- Property editors

### Phase 4: Objects & Mapping
- Object CRUD
- Property mapping
- Spare reassignment

### Phase 5: Interlocks & C&E Matrix
- Interlock editor
- Matrix view
- Consistency enforcement

### Phase 6: Exports
- Excel outputs
- Import validation

### Phase 7: Generation Invocation
- PLC routines (.L5X)
- FT View SE alarms
- FT View ME alarms
- Generation history

---

## 8. Data Storage
- PostgreSQL on unRAID
- Always-online access
- Server-side generation jobs

---

## 9. UI & Platform
- Flutter Web (primary)
- Future Flutter Desktop
- Riverpod state management
- Virtualized C&E matrix

---

## 10. Definition of Done
- All hardware, IO, objects, and interlocks persist in DB
- C&E matrix accurately reflects interlocks
- Excel exports generate correctly
- PLC routine and alarm generation invoke existing code only

---

## 11. Final Guardrails (For Codex)

**IMPORTANT**
- This application orchestrates generation — it does not implement logic
- PLC routines and alarms are generated by pre-existing code
- C&E is the single source of truth
- Addressing must always come from catalog templates

