/**
 * "What We Do" on the Projects page.
 * Projects come from the "Projects" tab of the CFH Website Events Google Sheet,
 * through the same Web app link as the events (window.CFH_EVENTS_SHEET in
 * assets/js/events-data.js). Server side: _setup/Projects.gs
 * The projects written in projects.html stay on the page if the sheet can't be reached.
 */
(function() {
  "use strict";
  const box = document.getElementById('programs')
  const url = String(window.CFH_EVENTS_SHEET || '')
  if (!box || !/\/exec(\?|$)/.test(url)) return

  const FALLBACK_PHOTO = 'assets/img/photos/borehole-ceremony.webp'
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]))
  const slug = s => String(s).toLowerCase().normalize('NFKD').replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '')
  const paras = t => String(t || '').split(/\n\s*\n/).map(p => p.trim()).filter(Boolean)
    .map(p => '<p>' + esc(p).replace(/\n/g, '<br>') + '</p>').join('')

  function row(p, i) {
    const id = slug(p.id || p.name) || 'project-' + (i + 1)
    return `<div class="row program align-items-center" id="${esc(id)}">
      <div class="col-lg-6 mb-4 mb-lg-0${i % 2 ? ' order-lg-2' : ''}">
        <img src="${esc(p.image || FALLBACK_PHOTO)}" class="img-fluid rounded-photo" alt="${esc(p.imageAlt || p.name)}" loading="lazy">
      </div>
      <div class="col-lg-6">
        ${p.tag ? `<span class="tag">${esc(p.tag)}</span>` : ''}
        <h3>${esc(p.name)}</h3>
        ${paras(p.description)}
      </div>
    </div>`
  }

  fetch(url + (url.includes('?') ? '&' : '?') + 'projects=1', { cache: 'no-store' })
    .then(r => r.json())
    .then(d => {
      const list = Array.isArray(d.projects) ? d.projects.filter(p => p && p.name) : []
      if (!list.length) return   // keep the backup projects
      box.innerHTML = list.map(row).join('')
      box.querySelectorAll('img').forEach(img => img.addEventListener('error', () => {
        if (!img.src.endsWith(FALLBACK_PHOTO)) img.src = FALLBACK_PHOTO
      }, { once: true }))
      // Links like projects.html#students: scroll again now that the projects are in place.
      if (location.hash) {
        const target = document.getElementById(decodeURIComponent(location.hash.slice(1)))
        if (target) target.scrollIntoView()
      }
    })
    .catch(() => { /* keep the backup projects */ })
})()
