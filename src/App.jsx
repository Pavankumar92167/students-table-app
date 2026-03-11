import { useState, useEffect, useRef, useMemo } from 'react'
import * as XLSX from 'xlsx'

// ─── Initial seed data ───────────────────────────────────────────────────────
const SEED_STUDENTS = [
  { id: 1, name: 'Aanya Sharma',    email: 'aanya.sharma@uni.edu',    age: 21 },
  { id: 2, name: 'Marcus Delacroix', email: 'marcus.d@college.edu',   age: 23 },
  { id: 3, name: 'Priya Nair',      email: 'priya.nair@campus.edu',   age: 20 },
  { id: 4, name: 'Leo Vandermeer',  email: 'leo.v@institute.edu',     age: 22 },
  { id: 5, name: 'Zara Okonkwo',    email: 'zara.okonkwo@uni.edu',    age: 24 },
]

let idCounter = SEED_STUDENTS.length + 1

// ─── Validation ───────────────────────────────────────────────────────────────
function validate(form) {
  const errs = {}
  if (!form.name.trim())          errs.name  = 'Name is required'
  else if (form.name.trim().length < 2) errs.name = 'Name must be at least 2 characters'
  if (!form.email.trim())         errs.email = 'Email is required'
  else if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(form.email)) errs.email = 'Enter a valid email address'
  if (!form.age)                  errs.age   = 'Age is required'
  else if (isNaN(Number(form.age)) || Number(form.age) < 5 || Number(form.age) > 100)
                                  errs.age   = 'Age must be between 5 and 100'
  return errs
}

// ─── Icons ────────────────────────────────────────────────────────────────────
const Icon = ({ name, size = 16 }) => {
  const icons = {
    edit: (
      <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round">
        <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>
        <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>
      </svg>
    ),
    trash: (
      <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round">
        <polyline points="3 6 5 6 21 6"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/>
      </svg>
    ),
    plus: (
      <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
        <line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/>
      </svg>
    ),
    download: (
      <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round">
        <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>
      </svg>
    ),
    search: (
      <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round">
        <circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>
      </svg>
    ),
    x: (
      <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
        <line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>
      </svg>
    ),
    alert: (
      <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round">
        <path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/>
      </svg>
    ),
    cap: (
      <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round">
        <path d="M22 10v6M2 10l10-5 10 5-10 5z"/><path d="M6 12v5c3 3 9 3 12 0v-5"/>
      </svg>
    ),
    sort: (
      <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round">
        <line x1="8" y1="6" x2="21" y2="6"/><line x1="8" y1="12" x2="21" y2="12"/><line x1="8" y1="18" x2="21" y2="18"/>
        <line x1="3" y1="6" x2="3.01" y2="6"/><line x1="3" y1="12" x2="3.01" y2="12"/><line x1="3" y1="18" x2="3.01" y2="18"/>
      </svg>
    ),
    sortAsc: (
      <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
        <polyline points="18 15 12 9 6 15"/>
      </svg>
    ),
    sortDesc: (
      <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
        <polyline points="6 9 12 15 18 9"/>
      </svg>
    ),
  }
  return icons[name] || null
}

// ─── Skeleton row ─────────────────────────────────────────────────────────────
function SkeletonRow({ delay = 0 }) {
  return (
    <tr style={{ animationDelay: `${delay}ms` }}>
      {[60, 140, 80, 40].map((w, i) => (
        <td key={i} style={{ padding: '16px 20px' }}>
          <div style={{
            height: 14, width: w, borderRadius: 4,
            background: 'linear-gradient(90deg, #e8e4dd 25%, #f0ece5 50%, #e8e4dd 75%)',
            backgroundSize: '200% 100%',
            animation: 'shimmer 1.4s infinite',
            animationDelay: `${delay * 0.1}s`
          }} />
        </td>
      ))}
      <td style={{ padding: '16px 20px' }}>
        <div style={{ display: 'flex', gap: 8 }}>
          {[60, 60].map((w, i) => (
            <div key={i} style={{
              height: 28, width: w, borderRadius: 4,
              background: 'linear-gradient(90deg, #e8e4dd 25%, #f0ece5 50%, #e8e4dd 75%)',
              backgroundSize: '200% 100%',
              animation: 'shimmer 1.4s infinite',
            }} />
          ))}
        </div>
      </td>
    </tr>
  )
}

// ─── Form Modal ───────────────────────────────────────────────────────────────
function StudentModal({ mode, student, onSave, onClose }) {
  const isEdit = mode === 'edit'
  const [form, setForm] = useState(
    isEdit ? { name: student.name, email: student.email, age: String(student.age) }
           : { name: '', email: '', age: '' }
  )
  const [errors, setErrors] = useState({})
  const [touched, setTouched] = useState({})
  const [saving, setSaving] = useState(false)
  const nameRef = useRef(null)

  useEffect(() => { nameRef.current?.focus() }, [])

  const handleChange = (field, val) => {
    setForm(f => ({ ...f, [field]: val }))
    if (touched[field]) {
      const errs = validate({ ...form, [field]: val })
      setErrors(e => ({ ...e, [field]: errs[field] }))
    }
  }

  const handleBlur = (field) => {
    setTouched(t => ({ ...t, [field]: true }))
    const errs = validate(form)
    setErrors(e => ({ ...e, [field]: errs[field] }))
  }

  const handleSubmit = async () => {
    const allTouched = { name: true, email: true, age: true }
    setTouched(allTouched)
    const errs = validate(form)
    setErrors(errs)
    if (Object.keys(errs).length) return

    setSaving(true)
    // Simulate API delay
    await new Promise(r => setTimeout(r, 700))
    onSave({ name: form.name.trim(), email: form.email.trim(), age: Number(form.age) })
    setSaving(false)
  }

  const handleKey = (e) => { if (e.key === 'Enter') handleSubmit() }

  return (
    <div style={styles.overlay} onClick={e => { if (e.target === e.currentTarget) onClose() }}>
      <div style={styles.modal} className="animate-fade">
        {/* Header */}
        <div style={styles.modalHeader}>
          <div>
            <div style={{ fontFamily: 'var(--font-display)', fontSize: 22, color: 'var(--ink)', letterSpacing: '-0.3px' }}>
              {isEdit ? 'Edit Student' : 'Add New Student'}
            </div>
            <div style={{ fontSize: 13, color: 'var(--text-muted)', marginTop: 2 }}>
              {isEdit ? "Update the student's information below" : 'Fill in the details to add a new student'}
            </div>
          </div>
          <button style={styles.iconBtn} onClick={onClose} aria-label="Close">
            <Icon name="x" size={18} />
          </button>
        </div>

        {/* Body */}
        <div style={styles.modalBody}>
          {['name', 'email', 'age'].map(field => (
            <div key={field} style={styles.fieldGroup}>
              <label style={styles.label}>
                {field.charAt(0).toUpperCase() + field.slice(1)}
                <span style={{ color: 'var(--accent)', marginLeft: 3 }}>*</span>
              </label>
              <input
                ref={field === 'name' ? nameRef : undefined}
                type={field === 'age' ? 'number' : field === 'email' ? 'email' : 'text'}
                value={form[field]}
                onChange={e => handleChange(field, e.target.value)}
                onBlur={() => handleBlur(field)}
                onKeyDown={handleKey}
                placeholder={
                  field === 'name' ? 'e.g. Aanya Sharma'
                  : field === 'email' ? 'e.g. student@university.edu'
                  : 'e.g. 21'
                }
                min={field === 'age' ? 5 : undefined}
                max={field === 'age' ? 100 : undefined}
                style={{
                  ...styles.input,
                  ...(errors[field] && touched[field] ? styles.inputError : {}),
                }}
              />
              {errors[field] && touched[field] && (
                <div style={styles.errorMsg}>
                  <Icon name="alert" size={12} />
                  <span>{errors[field]}</span>
                </div>
              )}
            </div>
          ))}
        </div>

        {/* Footer */}
        <div style={styles.modalFooter}>
          <button style={styles.btnSecondary} onClick={onClose} disabled={saving}>
            Cancel
          </button>
          <button style={{ ...styles.btnPrimary, opacity: saving ? 0.8 : 1 }} onClick={handleSubmit} disabled={saving}>
            {saving ? (
              <span style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                <span style={styles.spinner} />
                {isEdit ? 'Saving…' : 'Adding…'}
              </span>
            ) : (isEdit ? 'Save Changes' : 'Add Student')}
          </button>
        </div>
      </div>
    </div>
  )
}

// ─── Delete Confirm ───────────────────────────────────────────────────────────
function DeleteDialog({ student, onConfirm, onClose }) {
  const [deleting, setDeleting] = useState(false)

  const handleConfirm = async () => {
    setDeleting(true)
    await new Promise(r => setTimeout(r, 500))
    onConfirm()
    setDeleting(false)
  }

  return (
    <div style={styles.overlay} onClick={e => { if (e.target === e.currentTarget) onClose() }}>
      <div style={{ ...styles.modal, maxWidth: 420 }} className="animate-fade">
        <div style={{ padding: '28px 28px 0', textAlign: 'center' }}>
          <div style={{
            width: 56, height: 56, borderRadius: '50%',
            background: 'var(--danger-pale)', display: 'flex',
            alignItems: 'center', justifyContent: 'center',
            margin: '0 auto 16px', color: 'var(--danger)'
          }}>
            <Icon name="trash" size={22} />
          </div>
          <div style={{ fontFamily: 'var(--font-display)', fontSize: 20, marginBottom: 8 }}>
            Delete Student?
          </div>
          <div style={{ fontSize: 14, color: 'var(--text-secondary)', lineHeight: 1.6 }}>
            You&apos;re about to permanently remove <strong>{student.name}</strong> from the records.
            This action cannot be undone.
          </div>
        </div>
        <div style={{ ...styles.modalFooter, justifyContent: 'center', gap: 12, paddingTop: 24 }}>
          <button style={{ ...styles.btnSecondary, minWidth: 100 }} onClick={onClose} disabled={deleting}>
            Cancel
          </button>
          <button
            style={{ ...styles.btnPrimary, background: 'var(--danger)', minWidth: 100, opacity: deleting ? 0.8 : 1 }}
            onClick={handleConfirm}
            disabled={deleting}
          >
            {deleting ? (
              <span style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                <span style={styles.spinner} />
                Deleting…
              </span>
            ) : 'Yes, Delete'}
          </button>
        </div>
      </div>
    </div>
  )
}

// ─── Toast notification ───────────────────────────────────────────────────────
function Toast({ message, type, onDone }) {
  useEffect(() => {
    const t = setTimeout(onDone, 2800)
    return () => clearTimeout(t)
  }, [])
  const colors = {
    success: { bg: 'var(--success-pale)', border: 'var(--success)', text: 'var(--success)' },
    danger:  { bg: 'var(--danger-pale)',  border: 'var(--danger)',  text: 'var(--danger)'  },
    info:    { bg: '#eef2ff',             border: '#6366f1',        text: '#4338ca'        },
  }
  const c = colors[type] || colors.info
  return (
    <div style={{
      position: 'fixed', bottom: 28, right: 28, zIndex: 9999,
      background: c.bg, border: `1px solid ${c.border}`,
      color: c.text, padding: '12px 18px', borderRadius: 8,
      fontFamily: 'var(--font-body)', fontSize: 14, fontWeight: 500,
      boxShadow: 'var(--shadow-lg)', animation: 'slideInRight 0.3s cubic-bezier(.22,.68,0,1.2)',
      maxWidth: 320, lineHeight: 1.4
    }}>
      {message}
    </div>
  )
}

// ─── Main App ─────────────────────────────────────────────────────────────────
export default function App() {
  const [students, setStudents] = useState(SEED_STUDENTS)
  const [loading, setLoading] = useState(true)
  const [search, setSearch]   = useState('')
  const [sortKey, setSortKey] = useState('id')
  const [sortDir, setSortDir] = useState('asc')
  const [modal, setModal]     = useState(null)   // null | { mode: 'add'|'edit', student? }
  const [delTarget, setDelTarget] = useState(null)
  const [toast, setToast]     = useState(null)
  const [page, setPage]       = useState(1)
  const PER_PAGE = 8

  // Simulate initial data load
  useEffect(() => {
    const t = setTimeout(() => setLoading(false), 1200)
    return () => clearTimeout(t)
  }, [])

  // ── Filtering + Sorting ──────────────────────────────────────────────────
  const filtered = useMemo(() => {
    const q = search.toLowerCase()
    let rows = students.filter(s =>
      s.name.toLowerCase().includes(q) ||
      s.email.toLowerCase().includes(q) ||
      String(s.age).includes(q)
    )
    rows = [...rows].sort((a, b) => {
      let va = a[sortKey], vb = b[sortKey]
      if (typeof va === 'string') { va = va.toLowerCase(); vb = vb.toLowerCase() }
      if (va < vb) return sortDir === 'asc' ? -1 : 1
      if (va > vb) return sortDir === 'asc' ? 1 : -1
      return 0
    })
    return rows
  }, [students, search, sortKey, sortDir])

  const totalPages = Math.max(1, Math.ceil(filtered.length / PER_PAGE))
  const pageStudents = filtered.slice((page - 1) * PER_PAGE, page * PER_PAGE)

  useEffect(() => { if (page > totalPages) setPage(1) }, [filtered.length])

  // ── Sort toggle ────────────────────────────────────────────────────────
  const handleSort = (key) => {
    if (sortKey === key) setSortDir(d => d === 'asc' ? 'desc' : 'asc')
    else { setSortKey(key); setSortDir('asc') }
  }

  // ── CRUD ──────────────────────────────────────────────────────────────
  const handleAdd = (data) => {
    const newStudent = { id: idCounter++, ...data }
    setStudents(s => [...s, newStudent])
    setModal(null)
    showToast(`${data.name} added successfully!`, 'success')
  }

  const handleEdit = (data) => {
    setStudents(s => s.map(st => st.id === modal.student.id ? { ...st, ...data } : st))
    setModal(null)
    showToast(`${data.name}'s record updated.`, 'success')
  }

  const handleDelete = () => {
    const name = delTarget.name
    setStudents(s => s.filter(st => st.id !== delTarget.id))
    setDelTarget(null)
    showToast(`${name} has been removed.`, 'danger')
  }

  // ── Toast helper ───────────────────────────────────────────────────────
  const showToast = (message, type = 'info') => {
    setToast({ message, type, key: Date.now() })
  }

  // ── Excel Export ───────────────────────────────────────────────────────
  const handleExport = () => {
    const data = filtered.map(({ id, name, email, age }) => ({ ID: id, Name: name, Email: email, Age: age }))
    const ws = XLSX.utils.json_to_sheet(data)
    ws['!cols'] = [{ wch: 6 }, { wch: 26 }, { wch: 32 }, { wch: 8 }]
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, 'Students')
    XLSX.writeFile(wb, `students_${new Date().toISOString().slice(0,10)}.xlsx`)
    showToast(`Exported ${filtered.length} student${filtered.length !== 1 ? 's' : ''} to Excel`, 'info')
  }

  // ── Sort icon ─────────────────────────────────────────────────────────
  const SortIcon = ({ field }) => {
    if (sortKey !== field) return <span style={{ opacity: 0.3, marginLeft: 4 }}><Icon name="sort" size={12} /></span>
    return <span style={{ marginLeft: 4, color: 'var(--accent)' }}>
      <Icon name={sortDir === 'asc' ? 'sortAsc' : 'sortDesc'} size={13} />
    </span>
  }

  // ─────────────────────────────────────────────────────────────────────
  return (
    <div style={styles.page}>
      {/* Header */}
      <header style={styles.header}>
        <div style={styles.headerInner}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 14 }}>
            <div style={styles.logoMark}>
              <Icon name="cap" size={20} />
            </div>
            <div>
              <div style={styles.logoText}>Academia</div>
              <div style={styles.logoSub}>Student Records System</div>
            </div>
          </div>
          <div style={styles.headerBadge}>{students.length} students enrolled</div>
        </div>
      </header>

      {/* Main */}
      <main style={styles.main}>
        {/* Toolbar */}
        <div style={styles.toolbar}>
          <div>
            <h1 style={styles.pageTitle}>Student Directory</h1>
            <p style={styles.pageSubtitle}>
              {loading ? 'Loading records…' : `${filtered.length} of ${students.length} students${search ? ` matching "${search}"` : ''}`}
            </p>
          </div>
          <div style={styles.toolbarRight}>
            <div style={styles.searchWrap}>
              <span style={styles.searchIcon}><Icon name="search" size={15} /></span>
              <input
                type="text"
                placeholder="Search by name, email, age…"
                value={search}
                onChange={e => { setSearch(e.target.value); setPage(1) }}
                style={styles.searchInput}
              />
              {search && (
                <button style={styles.clearBtn} onClick={() => setSearch('')} aria-label="Clear search">
                  <Icon name="x" size={12} />
                </button>
              )}
            </div>
            <button style={styles.btnOutline} onClick={handleExport} title="Export visible rows to Excel">
              <Icon name="download" size={15} />
              <span>Export</span>
            </button>
            <button style={styles.btnPrimary} onClick={() => setModal({ mode: 'add' })}>
              <Icon name="plus" size={15} />
              <span>Add Student</span>
            </button>
          </div>
        </div>

        {/* Table Card */}
        <div style={styles.card}>
          <div style={styles.tableWrap}>
            <table style={styles.table}>
              <thead>
                <tr style={styles.theadRow}>
                  {[
                    { key: 'name',  label: 'Student Name' },
                    { key: 'email', label: 'Email Address' },
                    { key: 'age',   label: 'Age' },
                  ].map(col => (
                    <th key={col.key} style={styles.th} onClick={() => handleSort(col.key)}>
                      <span style={styles.thInner}>
                        {col.label}
                        <SortIcon field={col.key} />
                      </span>
                    </th>
                  ))}
                  <th style={{ ...styles.th, cursor: 'default' }}>Actions</th>
                </tr>
              </thead>
              <tbody>
                {loading ? (
                  Array.from({ length: 5 }).map((_, i) => <SkeletonRow key={i} delay={i * 60} />)
                ) : pageStudents.length === 0 ? (
                  <tr>
                    <td colSpan={4} style={styles.emptyCell}>
                      <div style={styles.emptyState}>
                        <div style={styles.emptyIcon}><Icon name="search" size={26} /></div>
                        <div style={styles.emptyTitle}>No students found</div>
                        <div style={styles.emptySub}>
                          {search ? `No results for "${search}". Try a different search.` : 'Get started by adding your first student.'}
                        </div>
                        {!search && (
                          <button style={{ ...styles.btnPrimary, marginTop: 16 }} onClick={() => setModal({ mode: 'add' })}>
                            <Icon name="plus" size={15} /><span>Add First Student</span>
                          </button>
                        )}
                      </div>
                    </td>
                  </tr>
                ) : pageStudents.map((student, idx) => (
                  <tr
                    key={student.id}
                    style={{ ...styles.tr, animationDelay: `${idx * 40}ms` }}
                    className="animate-fade"
                  >
                    <td style={styles.td}>
                      <div style={styles.nameCell}>
                        <div style={styles.avatar}>
                          {student.name.split(' ').map(w => w[0]).join('').slice(0, 2).toUpperCase()}
                        </div>
                        <span style={styles.nameText}>{student.name}</span>
                      </div>
                    </td>
                    <td style={styles.td}>
                      <span style={styles.emailText}>{student.email}</span>
                    </td>
                    <td style={styles.td}>
                      <span style={styles.ageBadge}>{student.age}</span>
                    </td>
                    <td style={styles.td}>
                      <div style={styles.actions}>
                        <button
                          style={styles.editBtn}
                          onClick={() => setModal({ mode: 'edit', student })}
                          title="Edit student"
                        >
                          <Icon name="edit" size={14} />
                          <span>Edit</span>
                        </button>
                        <button
                          style={styles.deleteBtn}
                          onClick={() => setDelTarget(student)}
                          title="Delete student"
                        >
                          <Icon name="trash" size={14} />
                          <span>Delete</span>
                        </button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          {/* Pagination */}
          {!loading && filtered.length > PER_PAGE && (
            <div style={styles.pagination}>
              <div style={styles.pageInfo}>
                Showing {(page - 1) * PER_PAGE + 1}–{Math.min(page * PER_PAGE, filtered.length)} of {filtered.length}
              </div>
              <div style={{ display: 'flex', gap: 4 }}>
                <button
                  style={{ ...styles.pageBtn, opacity: page === 1 ? 0.4 : 1 }}
                  disabled={page === 1}
                  onClick={() => setPage(p => p - 1)}
                >←</button>
                {Array.from({ length: totalPages }, (_, i) => i + 1).map(p => (
                  <button
                    key={p}
                    style={{ ...styles.pageBtn, ...(p === page ? styles.pageBtnActive : {}) }}
                    onClick={() => setPage(p)}
                  >{p}</button>
                ))}
                <button
                  style={{ ...styles.pageBtn, opacity: page === totalPages ? 0.4 : 1 }}
                  disabled={page === totalPages}
                  onClick={() => setPage(p => p + 1)}
                >→</button>
              </div>
            </div>
          )}
        </div>
      </main>

      {/* Modals */}
      {modal?.mode === 'add' && (
        <StudentModal mode="add" onSave={handleAdd} onClose={() => setModal(null)} />
      )}
      {modal?.mode === 'edit' && (
        <StudentModal mode="edit" student={modal.student} onSave={handleEdit} onClose={() => setModal(null)} />
      )}
      {delTarget && (
        <DeleteDialog student={delTarget} onConfirm={handleDelete} onClose={() => setDelTarget(null)} />
      )}
      {toast && (
        <Toast key={toast.key} message={toast.message} type={toast.type} onDone={() => setToast(null)} />
      )}
    </div>
  )
}

// ─── Style objects ────────────────────────────────────────────────────────────
const styles = {
  page: {
    minHeight: '100vh',
    display: 'flex',
    flexDirection: 'column',
  },
  header: {
    background: 'var(--ink)',
    borderBottom: '1px solid rgba(255,255,255,0.06)',
    position: 'sticky',
    top: 0,
    zIndex: 100,
  },
  headerInner: {
    maxWidth: 1140,
    margin: '0 auto',
    padding: '0 24px',
    height: 64,
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
  },
  logoMark: {
    width: 40, height: 40,
    background: 'var(--accent)',
    borderRadius: 10,
    display: 'flex', alignItems: 'center', justifyContent: 'center',
    color: 'var(--ink)', flexShrink: 0,
  },
  logoText: {
    fontFamily: 'var(--font-display)',
    fontSize: 18, color: '#fff',
    letterSpacing: '-0.2px', lineHeight: 1.2,
  },
  logoSub: { fontSize: 11, color: 'rgba(255,255,255,0.4)', letterSpacing: '0.05em', textTransform: 'uppercase' },
  headerBadge: {
    fontSize: 12, fontFamily: 'var(--font-mono)',
    color: 'rgba(255,255,255,0.45)',
    background: 'rgba(255,255,255,0.06)',
    border: '1px solid rgba(255,255,255,0.1)',
    padding: '4px 12px', borderRadius: 99,
  },
  main: {
    maxWidth: 1140, margin: '0 auto', padding: '36px 24px 60px',
    flex: 1, width: '100%',
  },
  toolbar: {
    display: 'flex', alignItems: 'flex-end',
    justifyContent: 'space-between', gap: 20,
    marginBottom: 24, flexWrap: 'wrap',
  },
  toolbarRight: { display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' },
  pageTitle: {
    fontFamily: 'var(--font-display)', fontSize: 32,
    letterSpacing: '-0.5px', color: 'var(--ink)', lineHeight: 1.2,
  },
  pageSubtitle: { fontSize: 14, color: 'var(--text-muted)', marginTop: 4 },
  searchWrap: {
    position: 'relative', display: 'flex', alignItems: 'center',
  },
  searchIcon: {
    position: 'absolute', left: 12, color: 'var(--text-muted)',
    pointerEvents: 'none', display: 'flex',
  },
  searchInput: {
    height: 38, paddingLeft: 36, paddingRight: 32, paddingTop: 0, paddingBottom: 0,
    border: '1px solid var(--border)', borderRadius: 'var(--radius)',
    fontSize: 14, color: 'var(--text-primary)',
    background: 'var(--surface-card)', width: 260,
    fontFamily: 'var(--font-body)', outline: 'none',
    transition: 'border-color 0.15s',
  },
  clearBtn: {
    position: 'absolute', right: 10,
    background: 'none', border: 'none', cursor: 'pointer',
    color: 'var(--text-muted)', display: 'flex', padding: 2,
    borderRadius: 4,
  },
  card: {
    background: 'var(--surface-card)',
    border: '1px solid var(--border)',
    borderRadius: 'var(--radius-lg)',
    boxShadow: 'var(--shadow-sm)',
    overflow: 'hidden',
  },
  tableWrap: { overflowX: 'auto' },
  table: { width: '100%', borderCollapse: 'collapse', minWidth: 560 },
  theadRow: { background: 'var(--surface)', borderBottom: '1px solid var(--border)' },
  th: {
    padding: '12px 20px', textAlign: 'left',
    fontSize: 11, fontWeight: 600,
    letterSpacing: '0.06em', textTransform: 'uppercase',
    color: 'var(--text-muted)', cursor: 'pointer',
    userSelect: 'none', whiteSpace: 'nowrap',
  },
  thInner: { display: 'inline-flex', alignItems: 'center' },
  tr: {
    borderBottom: '1px solid var(--border)',
    transition: 'background 0.12s',
  },
  td: { padding: '14px 20px', fontSize: 14, color: 'var(--text-primary)' },
  nameCell: { display: 'flex', alignItems: 'center', gap: 12 },
  avatar: {
    width: 34, height: 34, borderRadius: '50%',
    background: 'linear-gradient(135deg, var(--accent-pale) 0%, #f5e8cc 100%)',
    border: '1px solid var(--accent-light)',
    color: 'var(--accent)', fontSize: 11, fontWeight: 700,
    fontFamily: 'var(--font-mono)',
    display: 'flex', alignItems: 'center', justifyContent: 'center',
    flexShrink: 0, letterSpacing: '0.05em',
  },
  nameText: { fontWeight: 500, color: 'var(--ink)' },
  emailText: { fontFamily: 'var(--font-mono)', fontSize: 13, color: 'var(--text-secondary)' },
  ageBadge: {
    background: 'var(--surface)', border: '1px solid var(--border)',
    borderRadius: 99, padding: '2px 10px',
    fontSize: 13, fontFamily: 'var(--font-mono)', fontWeight: 500,
    color: 'var(--text-secondary)',
  },
  actions: { display: 'flex', gap: 8 },
  editBtn: {
    display: 'inline-flex', alignItems: 'center', gap: 5,
    height: 30, padding: '0 12px', borderRadius: 'var(--radius)',
    border: '1px solid var(--border)', background: 'var(--surface-card)',
    fontSize: 12, fontWeight: 500, cursor: 'pointer',
    color: 'var(--text-secondary)', fontFamily: 'var(--font-body)',
    transition: 'all 0.15s',
  },
  deleteBtn: {
    display: 'inline-flex', alignItems: 'center', gap: 5,
    height: 30, padding: '0 12px', borderRadius: 'var(--radius)',
    border: '1px solid transparent', background: 'transparent',
    fontSize: 12, fontWeight: 500, cursor: 'pointer',
    color: 'var(--danger)', fontFamily: 'var(--font-body)',
    transition: 'all 0.15s',
  },
  emptyCell: { textAlign: 'center', padding: '60px 20px' },
  emptyState: { display: 'flex', flexDirection: 'column', alignItems: 'center' },
  emptyIcon: {
    width: 56, height: 56, borderRadius: '50%',
    background: 'var(--surface)', border: '1px solid var(--border)',
    display: 'flex', alignItems: 'center', justifyContent: 'center',
    color: 'var(--text-muted)', marginBottom: 16,
  },
  emptyTitle: { fontFamily: 'var(--font-display)', fontSize: 20, color: 'var(--ink)', marginBottom: 6 },
  emptySub: { fontSize: 14, color: 'var(--text-muted)', maxWidth: 300 },
  pagination: {
    display: 'flex', alignItems: 'center', justifyContent: 'space-between',
    padding: '14px 20px', borderTop: '1px solid var(--border)',
    background: 'var(--surface)', flexWrap: 'wrap', gap: 12,
  },
  pageInfo: { fontSize: 13, color: 'var(--text-muted)', fontFamily: 'var(--font-mono)' },
  pageBtn: {
    width: 32, height: 32, borderRadius: 6,
    border: '1px solid var(--border)', background: 'var(--surface-card)',
    cursor: 'pointer', fontSize: 13, color: 'var(--text-secondary)',
    fontFamily: 'var(--font-body)', transition: 'all 0.12s',
    display: 'flex', alignItems: 'center', justifyContent: 'center',
  },
  pageBtnActive: {
    background: 'var(--ink)', color: '#fff',
    border: '1px solid var(--ink)',
  },
  overlay: {
    position: 'fixed', inset: 0, zIndex: 1000,
    background: 'rgba(14,14,18,0.55)',
    backdropFilter: 'blur(4px)',
    display: 'flex', alignItems: 'center', justifyContent: 'center',
    padding: 20, animation: 'overlayIn 0.2s ease',
  },
  modal: {
    background: 'var(--surface-card)',
    border: '1px solid var(--border)',
    borderRadius: 'var(--radius-lg)',
    boxShadow: 'var(--shadow-lg)',
    width: '100%', maxWidth: 480,
    animation: 'modalIn 0.25s cubic-bezier(.22,.68,0,1.2)',
  },
  modalHeader: {
    padding: '24px 24px 0',
    display: 'flex', alignItems: 'flex-start', justifyContent: 'space-between',
  },
  modalBody: { padding: '20px 24px', display: 'flex', flexDirection: 'column', gap: 16 },
  modalFooter: {
    padding: '0 24px 24px',
    display: 'flex', justifyContent: 'flex-end', gap: 10,
  },
  fieldGroup: { display: 'flex', flexDirection: 'column', gap: 6 },
  label: {
    fontSize: 13, fontWeight: 600, color: 'var(--text-primary)',
    letterSpacing: '0.01em',
  },
  input: {
    height: 40, padding: '0 12px',
    border: '1.5px solid var(--border)', borderRadius: 'var(--radius)',
    fontSize: 14, color: 'var(--text-primary)',
    background: 'var(--surface-card)', width: '100%',
    fontFamily: 'var(--font-body)', outline: 'none',
    transition: 'border-color 0.15s, box-shadow 0.15s',
  },
  inputError: { borderColor: 'var(--danger)' },
  errorMsg: {
    display: 'flex', alignItems: 'center', gap: 5,
    fontSize: 12, color: 'var(--danger)', fontWeight: 500,
  },
  btnPrimary: {
    display: 'inline-flex', alignItems: 'center', gap: 6,
    height: 38, padding: '0 16px', borderRadius: 'var(--radius)',
    background: 'var(--ink)', color: '#fff',
    border: 'none', fontSize: 14, fontWeight: 500,
    cursor: 'pointer', fontFamily: 'var(--font-body)',
    transition: 'opacity 0.15s',
    whiteSpace: 'nowrap',
  },
  btnSecondary: {
    display: 'inline-flex', alignItems: 'center', gap: 6,
    height: 38, padding: '0 16px', borderRadius: 'var(--radius)',
    background: 'transparent', color: 'var(--text-secondary)',
    border: '1px solid var(--border)', fontSize: 14, fontWeight: 500,
    cursor: 'pointer', fontFamily: 'var(--font-body)',
    transition: 'all 0.15s',
    whiteSpace: 'nowrap',
  },
  btnOutline: {
    display: 'inline-flex', alignItems: 'center', gap: 6,
    height: 38, padding: '0 14px', borderRadius: 'var(--radius)',
    background: 'transparent', color: 'var(--text-secondary)',
    border: '1px solid var(--border)', fontSize: 14, fontWeight: 500,
    cursor: 'pointer', fontFamily: 'var(--font-body)',
    transition: 'all 0.15s',
    whiteSpace: 'nowrap',
  },
  iconBtn: {
    width: 32, height: 32, borderRadius: 6,
    background: 'transparent', border: '1px solid transparent',
    cursor: 'pointer', color: 'var(--text-muted)',
    display: 'flex', alignItems: 'center', justifyContent: 'center',
    transition: 'all 0.15s',
  },
  spinner: {
    width: 14, height: 14, borderRadius: '50%',
    border: '2px solid rgba(255,255,255,0.3)',
    borderTopColor: '#fff',
    display: 'inline-block',
    animation: 'spin 0.7s linear infinite',
  },
}
