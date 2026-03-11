# 🎓 Academia – Students Table App

A production-grade React.js application for managing student records with full CRUD operations, search, sorting, pagination, Excel export, and a polished UI.

---

## ✨ Features

| Feature | Details |
|---|---|
| **Student List** | Columns: Name, Email, Age, Actions (Edit / Delete) |
| **Add Student** | Form with full validation — all fields mandatory, valid email enforced |
| **Edit Student** | Pre-filled modal, same validations, simulated async save |
| **Delete Student** | Confirmation dialog with simulated delete delay |
| **Search / Filter** | Real-time search across Name, Email, and Age |
| **Sort** | Click any column header to sort ascending/descending |
| **Pagination** | 8 rows per page |
| **Loading State** | Shimmer skeleton on initial load |
| **Excel Export** | Downloads filtered (or full) data as `.xlsx` |
| **Toast Notifications** | Slide-in feedback on every action |

---

## 🛠 Tech Stack

- **React 18** + **Vite**
- **xlsx** (SheetJS) for Excel export
- Pure in-memory state — no backend required
- No CSS framework — custom design system via CSS variables

---

## 🚀 Getting Started

### Prerequisites
- Node.js ≥ 16
- npm ≥ 8

### 1. Clone the Repository

```bash
git clone https://github.com/YOUR_USERNAME/students-table-app.git
cd students-table-app
```

### 2. Install Dependencies

```bash
npm install
```

### 3. Run Development Server

```bash
npm run dev
```

Open **http://localhost:5173** in your browser.

### 4. Build for Production

```bash
npm run build
```

Built files will be in the `dist/` folder.

### 5. Preview Production Build Locally

```bash
npm run preview
```

---

## 🌐 Deploying to Vercel

### Option A — Vercel CLI (Recommended)

```bash
# Install Vercel CLI globally
npm install -g vercel

# Login (first time only)
vercel login

# Deploy
vercel

# Follow the prompts:
# - Set up and deploy? → Yes
# - Which scope? → Your account
# - Link to existing project? → No
# - Project name? → students-table-app (or any name)
# - Directory? → ./
# - Override settings? → No

# For production deployment:
vercel --prod
```

### Option B — Vercel Dashboard (No CLI)

1. Push your code to GitHub
2. Go to [vercel.com/new](https://vercel.com/new)
3. Import your GitHub repository
4. Framework Preset: **Vite**
5. Build Command: `npm run build`
6. Output Directory: `dist`
7. Click **Deploy** — done!

---

## 🌐 Deploying to Netlify

### Option A — Netlify CLI

```bash
# Install Netlify CLI
npm install -g netlify-cli

# Build first
npm run build

# Deploy
netlify deploy --prod --dir=dist
```

### Option B — Netlify Dashboard

1. Build the project: `npm run build`
2. Go to [app.netlify.com](https://app.netlify.com)
3. Drag and drop the `dist/` folder onto the dashboard
4. Your site is live instantly!

---

## 📁 Project Structure

```
students-table-app/
├── public/
├── src/
│   ├── App.jsx          # Main application (all components inline)
│   ├── index.css        # Global styles & design tokens
│   └── main.jsx         # React entry point
├── index.html
├── package.json
├── vite.config.js
└── README.md
```

---

## 🎯 Optional Bonus — NestJS Backend

### Prerequisites
- Node.js ≥ 18
- PostgreSQL database running

### Setup

```bash
# Install NestJS CLI
npm install -g @nestjs/cli

# Create project
nest new students-backend
cd students-backend

# Install dependencies
npm install @nestjs/typeorm typeorm pg class-validator class-transformer

# Create Students module
nest generate resource students
```

### Student Entity (`src/students/student.entity.ts`)

```typescript
import { Entity, PrimaryGeneratedColumn, Column } from 'typeorm';

@Entity()
export class Student {
  @PrimaryGeneratedColumn()
  id: number;

  @Column()
  name: string;

  @Column({ unique: true })
  email: string;

  @Column()
  age: number;
}
```

### Configure DB (`src/app.module.ts`)

```typescript
TypeOrmModule.forRoot({
  type: 'postgres',
  host: 'localhost',
  port: 5432,
  username: 'postgres',
  password: 'yourpassword',
  database: 'students_db',
  entities: [Student],
  synchronize: true,  // dev only
})
```

### Run Backend

```bash
npm run start:dev
# API runs at http://localhost:3000
```

### API Endpoints

| Method | Endpoint | Description |
|---|---|---|
| GET | `/students` | Get all students |
| GET | `/students/:id` | Get student by ID |
| POST | `/students` | Create student |
| PATCH | `/students/:id` | Update student |
| DELETE | `/students/:id` | Delete student |

---

## 📝 Submission Checklist

- [x] All CRUD operations working (in-memory)
- [x] Form validation (required fields + email format)
- [x] Edit with pre-filled data
- [x] Delete with confirmation dialog
- [x] Simulated loading state
- [x] Excel download (filtered rows)
- [x] Ready for Vercel / Netlify deployment

---

## 📄 License

MIT — free to use for academic submissions and personal projects.
