# Project Decisions

## Backend Separation
- Backend API/service will live in a separate repository.
- Rationale: isolate DB access and generation jobs, keep Flutter web client focused on UI.

## Backend Framework
- Use `dart_frog` for the backend service.

## Generator Integration
- Existing PLC/HMI generator code will be supplied later.
- Current work should include placeholders/hooks only until Dart files are provided.
