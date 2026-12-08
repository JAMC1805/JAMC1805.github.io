import { buildResponseDocx } from './docx-export.js?v=20261208'
const source = document.getElementById('guide-data')
if (source) {
  const guide = JSON.parse(source.textContent)
  const key = `rutas-guide-${guide.id}`
  const name = document.getElementById('student-name'), group = document.getElementById('student-group')
  const fields = [...document.querySelectorAll('textarea[data-question]')]
  const status = document.getElementById('draft-status'), counter = document.getElementById('answer-count'), progress = document.getElementById('answer-progress')
  const download = document.getElementById('download-responses'), erase = document.getElementById('delete-draft')
  let storageAvailable = true, saveTimer, saved = false, changedVersion = false
  function values() {
    return { name:name.value, group:group.value, answers:Object.fromEntries(fields.map(f => [f.dataset.question, f.value])) }
  }
  function count() {
    const answered = fields.filter(f => f.value.trim()).length
    counter.textContent = `${answered} de ${fields.length} respuestas con texto`
    progress.value = answered
  }
  function save() {
    clearTimeout(saveTimer); saveTimer = undefined
    const draft = {...values(), revision:guide.version, savedAt:new Date().toISOString()}
    try {
      localStorage.setItem(key, JSON.stringify(draft)); storageAvailable = true; saved = true
      status.textContent = 'Borrador guardado en este dispositivo. No se ha enviado al profesor.'
    } catch {
      storageAvailable = false
      status.textContent = 'No se pudo guardar el borrador en este dispositivo. La descarga de respuestas sigue disponible.'
    }
  }
  try {
    const raw = localStorage.getItem(key)
    if (raw) {
      const draft = JSON.parse(raw)
      name.value = typeof draft.name === 'string' ? draft.name : ''
      group.value = typeof draft.group === 'string' ? draft.group : ''
      for (const field of fields) field.value = typeof draft.answers?.[field.dataset.question] === 'string' ? draft.answers[field.dataset.question] : ''
      changedVersion = draft.revision !== guide.version
      saved = true
      status.textContent = changedVersion ? 'Las preguntas se actualizaron. Las respuestas del borrador anterior requieren revisión.' : 'Borrador recuperado de este dispositivo. No se ha enviado al profesor.'
    }
  } catch {
    storageAvailable = false
    status.textContent = 'No se pudo recuperar el borrador. La descarga de respuestas sigue disponible.'
  }
  count()
  document.getElementById('response-form').addEventListener('input', () => {
    count(); clearTimeout(saveTimer)
    if (storageAvailable) status.textContent = 'Cambios pendientes de guardar en este dispositivo.'
    saveTimer = setTimeout(save, 700)
  })
  document.getElementById('response-form').addEventListener('submit', e => {e.preventDefault();clearTimeout(saveTimer);save()})
  window.addEventListener('pagehide', () => {if (saveTimer) {clearTimeout(saveTimer);save()}})
  download.addEventListener('click', () => {
    clearTimeout(saveTimer); save()
    try {
      const current = values()
      const bytes = buildResponseDocx(guide, current.answers, current)
      const url = URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'}))
      const a = document.createElement('a');a.href = url;a.download = `${guide.courseCode || 'HFIII'}-Clase-${String(guide.number).padStart(2,'0')}-Respuestas.docx`
      document.body.append(a);a.click();a.remove();setTimeout(() => URL.revokeObjectURL(url), 60000)
      document.getElementById('download-status').textContent = 'Documento de respuestas preparado. Su entrega al profesor se realiza por el medio acordado.'
    } catch {
      document.getElementById('download-status').textContent = 'No se pudo preparar la descarga. Las respuestas continúan visibles en el formulario.'
    }
  })
  erase.addEventListener('click', () => {
    if (!window.confirm('¿Eliminar el borrador de esta guía guardado en este dispositivo?')) return
    clearTimeout(saveTimer)
    saveTimer = undefined
    for (const field of fields) field.value = ''
    name.value = '';group.value = ''
    let removed = true
    try {localStorage.removeItem(key)} catch {removed = false}
    count();status.textContent = removed
      ? 'Borrador eliminado de este dispositivo.'
      : 'Los campos se vaciaron, pero no se pudo eliminar el borrador guardado en este dispositivo. Puede reaparecer al abrir la guía.'
    document.getElementById('download-status').textContent = ''
  })
  document.getElementById('response-workspace').hidden = false
  for (const element of document.querySelectorAll('[data-response-ui]')) element.hidden = false
}

const search = document.getElementById('guide-search')
if (search) {
  const rows = [...document.querySelectorAll('[data-guide-row]')]
  const normalize = value => value.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().trim()
  function filter() {
    const value = normalize(search.value), exact = value.match(/\bclase\s+(\d+)\b/)
    const words = value.replace(/\bclase\s+\d+\b/,'').split(/\s+/).filter(Boolean)
    let visible = 0
    for (const row of rows) {
      const match = (!exact || Number(row.dataset.number) === Number(exact[1])) && words.every(w => normalize(row.textContent).includes(w))
      row.hidden = !match;if (match) visible++
    }
    document.getElementById('guide-search-status').textContent = `${visible} ${visible === 1 ? 'guía encontrada' : 'guías encontradas'}.`
    document.getElementById('guide-empty').hidden = visible > 0
  }
  search.addEventListener('input',filter)
  document.getElementById('guide-search-form').addEventListener('submit', event => {
    event.preventDefault();filter();search.blur()
    const results = document.getElementById('guide-results')
    const viewport = window.visualViewport
    let timer, done = false
    const reveal = () => {
      if (done) return;done = true;clearTimeout(timer);viewport?.removeEventListener('resize',resize)
      results.focus({preventScroll:true})
      results.scrollIntoView({block:'start',behavior:matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth'})
    }
    const resize = () => {clearTimeout(timer);timer = setTimeout(reveal,150)}
    viewport?.addEventListener('resize',resize);timer = setTimeout(reveal,350)
  })
  filter()
}
