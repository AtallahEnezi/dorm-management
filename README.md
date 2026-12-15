# إدارة غرف السكن — Dormitory Room Management

A bilingual (Arabic RTL / English LTR) dormitory room & resident management web application built with **Next.js (App Router)**, **Supabase (PostgreSQL + RLS)**, and **Vercel**.

## Features
- **41 Rooms across 4 Floors** with live occupancy ring, floor progress bars, and filter pills (All, Free beds, Full, Empty).
- **Instant Search** by resident name, National ID (admin only), Staff ID, phone number, or room number (`/` shortcut).
- **Phone Directory** with alphabetical grouping, one-tap WhatsApp & phone call links, and a Missing Data filter for admins.
- **Role-Based Privacy**:
  - Public visitors can view rooms, occupancy, and the phone directory in read-only mode.
  - Resident National IDs (`resident_secrets`) are protected by PostgreSQL Row-Level Security (RLS) and are only visible to authenticated admins.
- **Admin Editing**:
  - Adjust bed counts, add/edit/delete residents, live duplicate ID/phone warnings, move residents between rooms with available beds.
  - **Excel/CSV Import & Export**: Auto-detect Arabic/English columns, multi-sheet selector, Add/Replace modes, Undo import, ready-to-use Excel template download, and full workbook export.
- **Light / Dark theme** + automatic Day / Night hero header.

## Local Development

1. Copy `.env.example` to `.env.local` and fill in your Supabase and admin credentials.
2. Install dependencies and run the dev server:

```bash
npm install
npm run dev
```

3. Open [http://localhost:3000](http://localhost:3000).

## Environment Variables

| Variable | Scope | Description |
| --- | --- | --- |
| `NEXT_PUBLIC_SUPABASE_URL` | Public | Supabase project URL |
| `NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY` | Public | Supabase publishable key |
| `SUPABASE_ADMIN_EMAIL` | Server-only | Internal Supabase Auth admin account email (`app_metadata.role = "admin"`) |
| `SUPABASE_ADMIN_PASSWORD` | Server-only | Internal Supabase Auth admin account password |
| `ADMIN_PASSWORD` | Server-only | Password entered in the app's Admin Login modal |
| `ADMIN_SESSION_SECRET` | Server-only | Random secret used to sign `HttpOnly` admin session cookies |
| `SHOW_ID_PUBLIC` | Server-only | `false` (default) to keep National IDs admin-only |

