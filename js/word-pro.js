/**
 * WordClone Pro v2.0 — References (Auto TOC, Footnotes, Captions, ABNT NBR 6023),
 * Review (Margin Comments Sidebar + Track Changes Accept/Reject),
 * Layout/Insert (Different First Page ABNT, Columns, Watermark, Page Color/Border,
 * Section Landscape, Floating Text Box, SVG Shapes, Equation Composer, Mail Merge),
 * and OfficeCloud Sync.
 */
(function (global) {
    'use strict';

    function escHtml(s) {
        return String(s == null ? '' : s)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    function stripTags(html) {
        return String(html || '').replace(/<[^>]+>/g, '');
    }

    const WordPro = {
        trackChangesEnabled: false,
        comments: [],
        citations: [],
        watermarkText: '',
        pageBgColor: '#ffffff',
        pageBorderStyle: 'none',
        cloudDocId: null,
        _mailMergeRows: [],
        _mailMergePreviewIdx: 0,

        isEn() {
            return (typeof currentLang !== 'undefined' && currentLang === 'en') || localStorage.getItem('office_lang') === 'en';
        },

        t(pt, en) {
            return this.isEn() ? en : pt;
        },

        toast(msg) {
            if (global.WordTypography && global.WordTypography.showToast) {
                global.WordTypography.showToast(msg);
            } else if (global.WordPaginator && global.WordPaginator.showToast) {
                global.WordPaginator.showToast(msg);
            }
        },

        // ---------- Pure Testable Helpers ----------
        formatAbntCitation(c) {
            if (!c || !c.author) return '';
            const rawAuthor = String(c.author).trim();
            const authors = rawAuthor.split(/\s*;\s*/).filter(Boolean);
            const surnames = authors.map(a => {
                if (a.includes(',')) return a.split(',')[0].trim().toUpperCase();
                const parts = a.trim().split(/\s+/);
                return parts[parts.length - 1].toUpperCase();
            });
            const authorPart = surnames.length > 3 ? `${surnames[0]} et al.` : surnames.join('; ');
            const year = String(c.year || 's.d.').trim();
            const page = c.page ? `, p. ${String(c.page).trim()}` : '';
            return `(${authorPart}, ${year}${page})`;
        },

        formatAbntReference(c) {
            if (!c) return '';
            const rawAuthor = String(c.author || 'AUTOR').trim();
            let abntAuthor = rawAuthor;
            if (!rawAuthor.includes(',')) {
                const parts = rawAuthor.split(/\s+/);
                if (parts.length > 1) {
                    const last = parts.pop().toUpperCase();
                    abntAuthor = `${last}, ${parts.join(' ')}`;
                } else {
                    abntAuthor = rawAuthor.toUpperCase();
                }
            } else {
                const [last, rest] = rawAuthor.split(',');
                abntAuthor = `${last.trim().toUpperCase()}, ${(rest || '').trim()}`;
            }
            const title = String(c.title || 'Sem título').trim();
            const city = String(c.city || 'S.l.').trim();
            const pub = String(c.publisher || 's.n.').trim();
            const year = String(c.year || 's.d.').trim();
            const ed = c.edition ? ` ${c.edition}. ed.` : '';
            return `${abntAuthor}. **${title}**.${ed} ${city}: ${pub}, ${year}.`;
        },

        parseCsvRecords(text) {
            const lines = String(text || '').trim().split(/\r?\n/).filter(l => l.trim());
            if (lines.length < 2) return [];
            const delim = lines[0].includes(';') && !lines[0].includes(',') ? ';' : ',';
            const splitLine = (line) => {
                const out = [];
                let cur = '';
                let inQ = false;
                for (let i = 0; i < line.length; i++) {
                    const ch = line[i];
                    if (ch === '"') {
                        if (inQ && line[i + 1] === '"') { cur += '"'; i++; }
                        else inQ = !inQ;
                    } else if (ch === delim && !inQ) {
                        out.push(cur.trim());
                        cur = '';
                    } else {
                        cur += ch;
                    }
                }
                out.push(cur.trim());
                return out;
            };
            const headers = splitLine(lines[0]);
            return lines.slice(1).map(l => {
                const cols = splitLine(l);
                const row = {};
                headers.forEach((h, i) => { row[h] = cols[i] !== undefined ? cols[i] : ''; });
                return row;
            });
        },

        applyMailMergeTemplate(templateHtml, recordObj) {
            const rec = recordObj || {};
            const lowerMap = {};
            Object.entries(rec).forEach(([k, v]) => { lowerMap[k.toLowerCase().trim()] = v; });
            return String(templateHtml || '').replace(/\{\{\s*([^{}]+?)\s*\}\}/g, (_, key) => {
                const k = key.trim().toLowerCase();
                return lowerMap[k] !== undefined ? escHtml(lowerMap[k]) : `{{${key}}}`;
            });
        },

        resolveTrackChangesHtml(html, mode = 'accept') {
            const str = String(html || '');
            if (typeof document !== 'undefined') {
                const div = document.createElement('div');
                div.innerHTML = str;
                if (mode === 'accept') {
                    div.querySelectorAll('del.word-track-del').forEach(el => el.remove());
                    div.querySelectorAll('ins.word-track-ins').forEach(el => {
                        el.replaceWith(...Array.from(el.childNodes));
                    });
                } else {
                    div.querySelectorAll('ins.word-track-ins').forEach(el => el.remove());
                    div.querySelectorAll('del.word-track-del').forEach(el => {
                        el.replaceWith(...Array.from(el.childNodes));
                    });
                }
                return div.innerHTML;
            }
            if (mode === 'accept') {
                return str
                    .replace(/<del\b[^>]*class="[^"]*word-track-del[^"]*"[^>]*>[\s\S]*?<\/del>/gi, '')
                    .replace(/<ins\b[^>]*class="[^"]*word-track-ins[^"]*"[^>]*>([\s\S]*?)<\/ins>/gi, '$1');
            }
            return str
                .replace(/<ins\b[^>]*class="[^"]*word-track-ins[^"]*"[^>]*>[\s\S]*?<\/ins>/gi, '')
                .replace(/<del\b[^>]*class="[^"]*word-track-del[^"]*"[^>]*>([\s\S]*?)<\/del>/gi, '$1');
        },

        // ---------- Lifecycle ----------
        init() {
            this.loadMetaFromLocal();
            this.bindTrackChangesHandler();
            this.applyVisualDecorations();
            this.renderCommentsSidebar();
        },

        saveMetaToLocal() {
            try {
                localStorage.setItem('wordpro_meta', JSON.stringify({
                    comments: this.comments,
                    citations: this.citations,
                    watermarkText: this.watermarkText,
                    pageBgColor: this.pageBgColor,
                    pageBorderStyle: this.pageBorderStyle,
                    differentFirstPage: !!(global.WordPaginator && global.WordPaginator.differentFirstPage),
                    headerText: (global.WordPaginator && global.WordPaginator.headerText) || '',
                    footerText: (global.WordPaginator && global.WordPaginator.footerText) || ''
                }));
            } catch (_) {}
        },

        loadMetaFromLocal() {
            try {
                const raw = localStorage.getItem('wordpro_meta');
                if (!raw) return;
                const m = JSON.parse(raw);
                if (Array.isArray(m.comments)) this.comments = m.comments;
                if (Array.isArray(m.citations)) this.citations = m.citations;
                if (m.watermarkText !== undefined) this.watermarkText = m.watermarkText;
                if (m.pageBgColor) this.pageBgColor = m.pageBgColor;
                if (m.pageBorderStyle) this.pageBorderStyle = m.pageBorderStyle;
                if (global.WordPaginator) {
                    if (m.headerText !== undefined) global.WordPaginator.headerText = m.headerText;
                    if (m.footerText !== undefined) global.WordPaginator.footerText = m.footerText;
                    if (m.differentFirstPage !== undefined && global.WordPaginator.setDifferentFirstPage) {
                        global.WordPaginator.setDifferentFirstPage(!!m.differentFirstPage);
                    }
                }
            } catch (_) {}
        },

        getActivePage() {
            const sel = window.getSelection && window.getSelection();
            if (sel && sel.rangeCount) {
                const node = sel.getRangeAt(0).startContainer;
                const el = node.nodeType === 1 ? node : node.parentElement;
                const page = el && el.closest('.word-page');
                if (page) return page;
            }
            return document.querySelector('#pagesContainer .word-page');
        },

        insertHtmlAtCursor(html) {
            const page = this.getActivePage();
            const body = page && page.querySelector('.page-body-zone');
            if (!body) return;
            const sel = window.getSelection();
            if (sel && sel.rangeCount && body.contains(sel.getRangeAt(0).commonAncestorContainer)) {
                document.execCommand('insertHTML', false, html);
            } else {
                const div = document.createElement('div');
                div.innerHTML = html;
                while (div.firstChild) body.appendChild(div.firstChild);
            }
            if (global.handleEditorInput) global.handleEditorInput();
        },

        // ---------- References: Auto TOC, Footnotes, Captions, ABNT ----------
        insertAutoToc() {
            const pages = Array.from(document.querySelectorAll('#pagesContainer .word-page'));
            if (!pages.length) return;
            const entries = [];
            let seq = 1;
            pages.forEach((p, idx) => {
                const pNum = parseInt(p.dataset.pageNumber || (idx + 1), 10);
                p.querySelectorAll('.page-body-zone h1, .page-body-zone h2, .page-body-zone h3').forEach(h => {
                    if (h.closest('.word-toc')) return;
                    if (!h.id) h.id = `toc_h_${seq++}`;
                    const lvl = parseInt(h.tagName[1], 10);
                    entries.push({ lvl, text: h.textContent.trim(), page: pNum, id: h.id });
                });
            });

            const rowsHtml = entries.length
                ? entries.map(e => `
                    <div class="word-toc-row" style="display:flex;justify-content:space-between;padding-left:${(e.lvl - 1) * 18}px;border-bottom:1px dotted #cbd5e1;padding-top:3px;padding-bottom:3px;font-size:12px;">
                        <a href="#${escHtml(e.id)}" style="color:#1e293b;text-decoration:none;font-weight:${e.lvl === 1 ? '700' : '400'};">${escHtml(e.text)}</a>
                        <span style="font-weight:600;color:#475569;">${e.page}</span>
                    </div>`).join('')
                : `<div class="text-xs italic text-gray-500">${this.t('Use Título 1 / Título 2 no texto e clique em Atualizar Sumário.', 'Apply Heading 1 / Heading 2 styles and click Update TOC.')}</div>`;

            const tocHtml = `<div class="word-toc" contenteditable="false" style="border:1px solid #cbd5e1;border-radius:8px;padding:14px 18px;margin:12px 0;background:#f8fafc;">
                <div style="font-weight:800;font-size:14px;text-transform:uppercase;color:#185abd;margin-bottom:8px;letter-spacing:0.5px;">${this.t('Sumário', 'Table of Contents')}</div>
                ${rowsHtml}
            </div>`;

            const existing = document.querySelector('.word-toc');
            if (existing) {
                existing.outerHTML = tocHtml;
                if (global.handleEditorInput) global.handleEditorInput();
            } else {
                const firstBody = pages[0].querySelector('.page-body-zone');
                const tmp = document.createElement('div');
                tmp.innerHTML = tocHtml;
                firstBody.prepend(tmp.firstElementChild);
                if (global.handleEditorInput) global.handleEditorInput();
            }
            this.toast('📑 ' + this.t('Sumário atualizado!', 'Table of Contents updated!'));
        },

        insertFootnote() {
            const noteText = prompt(this.t('Texto da nota de rodapé:', 'Footnote text:'));
            if (!noteText || !noteText.trim()) return;
            const existingCount = document.querySelectorAll('.word-fn-ref').length;
            const num = existingCount + 1;
            this.insertHtmlAtCursor(`<sup class="word-fn-ref" data-fn-num="${num}" style="color:#185abd;font-weight:700;cursor:pointer;">[${num}]</sup>`);

            const page = this.getActivePage();
            if (page) {
                let fnZone = page.querySelector('.word-footnotes-zone');
                if (!fnZone) {
                    fnZone = document.createElement('div');
                    fnZone.className = 'word-footnotes-zone';
                    fnZone.style.cssText = 'border-top:1px solid #94a3b8;margin-top:18px;padding-top:6px;font-size:10px;color:#334155;';
                    const body = page.querySelector('.page-body-zone');
                    if (body) body.appendChild(fnZone);
                }
                const entry = document.createElement('div');
                entry.innerHTML = `<strong>[${num}]</strong> ${escHtml(noteText.trim())}`;
                fnZone.appendChild(entry);
            }
            if (global.handleEditorInput) global.handleEditorInput();
        },

        insertCaption(kind = 'Figure') {
            const existing = document.querySelectorAll(`.word-caption[data-caption-kind="${kind}"]`).length + 1;
            const label = kind === 'Table' ? this.t('Tabela', 'Table') : this.t('Figura', 'Figure');
            const title = prompt(`${label} ${existing}:`, this.t('Descrição', 'Description')) || '';
            this.insertHtmlAtCursor(`<p class="word-caption" data-caption-kind="${kind}" style="font-size:11px;color:#475569;text-align:center;margin:6px 0;"><strong>${label} ${existing}:</strong> ${escHtml(title)}</p><p></p>`);
        },

        openAbntModal() {
            let modal = document.getElementById('wordAbntModal');
            if (!modal) {
                modal = document.createElement('div');
                modal.id = 'wordAbntModal';
                modal.className = 'fixed inset-0 bg-black/60 z-50 flex items-center justify-center p-4';
                modal.onclick = () => modal.classList.add('hidden');
                modal.innerHTML = `
                    <div class="bg-white dark:bg-gray-900 rounded-xl max-w-2xl w-full p-5 shadow-2xl border border-gray-200 dark:border-gray-700" onclick="event.stopPropagation()">
                        <div class="flex items-center justify-between mb-3">
                            <h3 class="font-bold text-sm flex items-center gap-2 text-blue-700 dark:text-blue-400"><i class="fa-solid fa-graduation-cap"></i> Citações & Referências ABNT NBR 6023</h3>
                            <button onclick="document.getElementById('wordAbntModal').classList.add('hidden')" class="text-gray-400">✕</button>
                        </div>
                        <div class="grid grid-cols-1 md:grid-cols-2 gap-2.5 text-xs mb-3">
                            <input id="abntAuthor" placeholder="Autor (ex: Silva, João)" class="border rounded px-2.5 py-1.5 dark:bg-gray-800 dark:border-gray-700">
                            <input id="abntTitle" placeholder="Título da Obra" class="border rounded px-2.5 py-1.5 dark:bg-gray-800 dark:border-gray-700">
                            <input id="abntCity" placeholder="Cidade (ex: São Paulo)" class="border rounded px-2.5 py-1.5 dark:bg-gray-800 dark:border-gray-700">
                            <input id="abntPublisher" placeholder="Editora" class="border rounded px-2.5 py-1.5 dark:bg-gray-800 dark:border-gray-700">
                            <input id="abntYear" placeholder="Ano (ex: 2025)" class="border rounded px-2.5 py-1.5 dark:bg-gray-800 dark:border-gray-700">
                            <input id="abntPage" placeholder="Página opcional (ex: 42)" class="border rounded px-2.5 py-1.5 dark:bg-gray-800 dark:border-gray-700">
                        </div>
                        <div class="flex gap-2 mb-3">
                            <button onclick="WordPro.addAbntSource()" class="px-3 py-1.5 bg-blue-600 text-white rounded text-xs font-bold">+ Adicionar Fonte & Inserir Citação</button>
                            <button onclick="WordPro.insertBibliography()" class="px-3 py-1.5 bg-emerald-600 text-white rounded text-xs font-bold">📚 Inserir Bibliografia ABNT no Documento</button>
                        </div>
                        <div id="abntSourcesList" class="max-h-48 overflow-y-auto space-y-1.5 text-xs"></div>
                    </div>`;
                document.body.appendChild(modal);
            }
            this.renderAbntSources();
            modal.classList.remove('hidden');
        },

        addAbntSource() {
            const c = {
                id: Date.now(),
                author: document.getElementById('abntAuthor').value.trim(),
                title: document.getElementById('abntTitle').value.trim(),
                city: document.getElementById('abntCity').value.trim(),
                publisher: document.getElementById('abntPublisher').value.trim(),
                year: document.getElementById('abntYear').value.trim(),
                page: document.getElementById('abntPage').value.trim()
            };
            if (!c.author || !c.title) {
                alert(this.t('Informe ao menos Autor e Título.', 'Provide at least Author and Title.'));
                return;
            }
            this.citations.push(c);
            this.saveMetaToLocal();
            this.renderAbntSources();
            const inlineCit = this.formatAbntCitation(c);
            this.insertHtmlAtCursor(` <span>${escHtml(inlineCit)}</span> `);
            document.getElementById('wordAbntModal').classList.add('hidden');
        },

        renderAbntSources() {
            const box = document.getElementById('abntSourcesList');
            if (!box) return;
            if (!this.citations.length) {
                box.innerHTML = `<div class="text-gray-400 italic">${this.t('Nenhuma fonte cadastrada.', 'No sources saved yet.')}</div>`;
                return;
            }
            box.innerHTML = this.citations.map((c, idx) => {
                const refTxt = this.formatAbntReference(c).replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>');
                return `
                    <div class="p-2 border rounded flex items-center justify-between gap-2 bg-gray-50 dark:bg-gray-800">
                        <div>${refTxt}</div>
                        <div class="flex gap-1 flex-shrink-0">
                            <button onclick="WordPro.insertHtmlAtCursor(' ' + WordPro.formatAbntCitation(WordPro.citations[${idx}]) + ' ')" class="px-2 py-0.5 bg-blue-100 text-blue-700 rounded">${escHtml(this.formatAbntCitation(c))}</button>
                            <button onclick="WordPro.citations.splice(${idx},1);WordPro.saveMetaToLocal();WordPro.renderAbntSources();" class="px-2 py-0.5 text-red-600">✕</button>
                        </div>
                    </div>`;
            }).join('');
        },

        insertBibliography() {
            if (!this.citations.length) {
                this.toast(this.t('Adicione pelo menos 1 referência primeiro.', 'Add at least 1 source first.'));
                return;
            }
            const sorted = this.citations.slice().sort((a, b) => a.author.localeCompare(b.author));
            const itemsHtml = sorted.map(c => {
                const html = this.formatAbntReference(c).replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>');
                return `<p style="margin-bottom:10px;line-height:1.2;">${html}</p>`;
            }).join('');
            this.insertHtmlAtCursor(`<h2 class="text-xl font-bold mt-6 mb-3">REFERÊNCIAS</h2><div class="word-bibliography">${itemsHtml}</div>`);
            const modal = document.getElementById('wordAbntModal');
            if (modal) modal.classList.add('hidden');
            this.toast('📚 ' + this.t('Referências ABNT inseridas!', 'ABNT Bibliography inserted!'));
        },

        // ---------- Review: Margin Comments Sidebar & Track Changes ----------
        toggleCommentsSidebar(forceOpen = null) {
            let panel = document.getElementById('wordCommentsSidebar');
            if (!panel) {
                panel = document.createElement('aside');
                panel.id = 'wordCommentsSidebar';
                panel.className = 'hidden fixed right-4 top-36 bottom-12 w-72 bg-white dark:bg-gray-900 border border-gray-300 dark:border-gray-700 rounded-xl shadow-2xl z-40 flex flex-col overflow-hidden';
                panel.innerHTML = `
                    <div class="px-4 py-2.5 bg-amber-50 dark:bg-gray-800 border-b border-gray-200 dark:border-gray-700 flex items-center justify-between">
                        <span class="font-bold text-xs flex items-center gap-1.5"><i class="fa-regular fa-comments text-amber-600"></i> ${this.t('Comentários', 'Comments')}</span>
                        <div class="flex items-center gap-1.5">
                            <button onclick="WordPro.addComment()" class="px-2 py-0.5 bg-amber-500 text-white rounded text-[11px] font-bold">+ Novo</button>
                            <button onclick="document.getElementById('wordCommentsSidebar').classList.add('hidden')" class="text-gray-400">✕</button>
                        </div>
                    </div>
                    <div id="wordCommentsList" class="p-3 flex-1 overflow-y-auto space-y-2.5 text-xs"></div>`;
                document.body.appendChild(panel);
            }
            if (forceOpen === true) panel.classList.remove('hidden');
            else if (forceOpen === false) panel.classList.add('hidden');
            else panel.classList.toggle('hidden');
            this.renderCommentsSidebar();
        },

        addComment() {
            const text = prompt(this.t('Escreva seu comentário:', 'Enter your comment:'));
            if (!text || !text.trim()) return;
            const id = 'cmt_' + Date.now();
            const sel = window.getSelection();
            let snippet = '';
            if (sel && sel.rangeCount && !sel.isCollapsed) {
                const range = sel.getRangeAt(0);
                snippet = range.toString().slice(0, 40);
                const mark = document.createElement('mark');
                mark.className = 'word-comment-mark';
                mark.setAttribute('data-comment-id', id);
                try {
                    range.surroundContents(mark);
                } catch (_) {
                    mark.textContent = range.toString();
                    range.deleteContents();
                    range.insertNode(mark);
                }
            } else {
                this.insertHtmlAtCursor(`<mark class="word-comment-mark" data-comment-id="${id}">💬</mark>`);
            }
            const user = (global.GoogleAuth && global.GoogleAuth.getUser && global.GoogleAuth.getUser()) || null;
            this.comments.push({
                id,
                author: (user && user.name) || 'Autor',
                text: text.trim(),
                snippet,
                date: new Date().toLocaleDateString('pt-BR'),
                resolved: false
            });
            this.saveMetaToLocal();
            this.toggleCommentsSidebar(true);
            if (global.handleEditorInput) global.handleEditorInput();
        },

        renderCommentsSidebar() {
            const list = document.getElementById('wordCommentsList');
            if (!list) return;
            if (!this.comments.length) {
                list.innerHTML = `<div class="text-gray-400 italic text-center py-6">${this.t('Selecione um trecho e clique em + Novo Comentário.', 'Select text and click + New Comment.')}</div>`;
                return;
            }
            list.innerHTML = this.comments.map((c, i) => `
                <div onclick="WordPro.focusComment('${c.id}')" class="p-2.5 rounded-lg border cursor-pointer transition-all ${c.resolved ? 'bg-gray-50 opacity-65' : 'bg-amber-50/70 border-amber-200 hover:border-amber-400'}">
                    <div class="flex items-center justify-between font-bold text-[11px] mb-1">
                        <span>${escHtml(c.author)} • ${escHtml(c.date)}</span>
                        <div class="flex gap-1.5" onclick="event.stopPropagation()">
                            <button onclick="WordPro.resolveComment(${i})" title="Resolver" class="text-emerald-600">✓</button>
                            <button onclick="WordPro.deleteComment(${i})" title="Excluir" class="text-red-500">✕</button>
                        </div>
                    </div>
                    ${c.snippet ? `<div class="text-[10px] italic text-gray-500 mb-1">"${escHtml(c.snippet)}"</div>` : ''}
                    <div class="text-gray-800 dark:text-gray-200">${escHtml(c.text)}</div>
                </div>`).join('');
        },

        focusComment(id) {
            const mark = document.querySelector(`.word-comment-mark[data-comment-id="${id}"]`);
            if (mark) {
                mark.scrollIntoView({ behavior: 'smooth', block: 'center' });
                mark.style.outline = '2px solid #f59e0b';
                setTimeout(() => { mark.style.outline = ''; }, 1500);
            }
        },

        resolveComment(idx) {
            if (!this.comments[idx]) return;
            this.comments[idx].resolved = !this.comments[idx].resolved;
            this.saveMetaToLocal();
            this.renderCommentsSidebar();
        },

        deleteComment(idx) {
            const c = this.comments[idx];
            if (!c) return;
            const mark = document.querySelector(`.word-comment-mark[data-comment-id="${c.id}"]`);
            if (mark) mark.replaceWith(...Array.from(mark.childNodes));
            this.comments.splice(idx, 1);
            this.saveMetaToLocal();
            this.renderCommentsSidebar();
            if (global.handleEditorInput) global.handleEditorInput();
        },

        toggleTrackChanges() {
            this.trackChangesEnabled = !this.trackChangesEnabled;
            const btn = document.getElementById('btnTrackChanges');
            if (btn) btn.classList.toggle('active', this.trackChangesEnabled);
            this.toast(this.trackChangesEnabled
                ? '📝 ' + this.t('Controle de Alterações ATIVADO', 'Track Changes ENABLED')
                : '📝 ' + this.t('Controle de Alterações desativado', 'Track Changes disabled'));
        },

        bindTrackChangesHandler() {
            const container = document.getElementById('pagesContainer');
            if (!container || container.dataset.trackBound) return;
            container.dataset.trackBound = '1';
            container.addEventListener('beforeinput', (e) => {
                if (!this.trackChangesEnabled) return;
                const body = e.target && e.target.closest('.page-body-zone');
                if (!body) return;

                if (e.inputType === 'insertText' && e.data) {
                    e.preventDefault();
                    const sel = window.getSelection();
                    if (!sel || !sel.rangeCount) return;
                    const range = sel.getRangeAt(0);
                    range.deleteContents();
                    const ins = document.createElement('ins');
                    ins.className = 'word-track-ins';
                    ins.textContent = e.data;
                    range.insertNode(ins);
                    range.setStartAfter(ins);
                    range.collapse(true);
                    sel.removeAllRanges();
                    sel.addRange(range);
                    if (global.handleEditorInput) global.handleEditorInput();
                } else if ((e.inputType === 'deleteContentBackward' || e.inputType === 'deleteContentForward')) {
                    const sel = window.getSelection();
                    if (sel && sel.rangeCount && !sel.isCollapsed) {
                        e.preventDefault();
                        const range = sel.getRangeAt(0);
                        const del = document.createElement('del');
                        del.className = 'word-track-del';
                        del.textContent = range.toString();
                        range.deleteContents();
                        range.insertNode(del);
                        if (global.handleEditorInput) global.handleEditorInput();
                    }
                }
            });
        },

        acceptAllChanges() {
            document.querySelectorAll('#pagesContainer .page-body-zone').forEach(body => {
                body.innerHTML = this.resolveTrackChangesHtml(body.innerHTML, 'accept');
            });
            if (global.handleEditorInput) global.handleEditorInput();
            this.toast('✅ ' + this.t('Todas as alterações aceitas!', 'All changes accepted!'));
        },

        rejectAllChanges() {
            document.querySelectorAll('#pagesContainer .page-body-zone').forEach(body => {
                body.innerHTML = this.resolveTrackChangesHtml(body.innerHTML, 'reject');
            });
            if (global.handleEditorInput) global.handleEditorInput();
            this.toast('↩️ ' + this.t('Todas as alterações rejeitadas!', 'All changes rejected!'));
        },

        // ---------- Layout: First Page Diff, Columns, Watermark, Color/Border, Section Landscape ----------
        toggleDifferentFirstPage() {
            if (!global.WordPaginator) return;
            const nextVal = !global.WordPaginator.differentFirstPage;
            global.WordPaginator.setDifferentFirstPage(nextVal);
            const btn = document.getElementById('btnAbntFirstPage');
            if (btn) btn.classList.toggle('active', nextVal);
            this.saveMetaToLocal();
            this.toast(nextVal
                ? this.t('1ª Página Diferente ABNT ativada!', 'Different First Page enabled!')
                : this.t('1ª Página Diferente desativada.', 'Different First Page disabled.'));
        },

        setColumns(count) {
            const n = Math.max(1, Math.min(3, parseInt(count, 10) || 1));
            document.querySelectorAll('#pagesContainer .page-body-zone').forEach(body => {
                body.style.columnCount = n > 1 ? String(n) : '';
                body.style.columnGap = n > 1 ? '24px' : '';
            });
            this.toast(`${this.t('Colunas:', 'Columns:')} ${n}`);
        },

        promptWatermark() {
            const val = prompt(this.t('Texto da Marca d\'Água (vazio remove):', 'Watermark text (leave blank to clear):'), this.watermarkText || 'CONFIDENCIAL');
            if (val === null) return;
            this.setWatermark(val.trim());
        },

        setWatermark(text) {
            this.watermarkText = text;
            this.saveMetaToLocal();
            this.applyVisualDecorations();
        },

        toggleActivePageLandscape() {
            const page = this.getActivePage();
            if (!page) return;
            page.classList.toggle('page-landscape');
            if (global.WordPaginator) global.WordPaginator.checkPagination();
            this.toast(page.classList.contains('page-landscape')
                ? this.t('Seção alterada para Paisagem!', 'Page section set to Landscape!')
                : this.t('Seção alterada para Retrato!', 'Page section set to Portrait!'));
        },

        openPageDesignModal() {
            let modal = document.getElementById('wordPageDesignModal');
            if (!modal) {
                modal = document.createElement('div');
                modal.id = 'wordPageDesignModal';
                modal.className = 'fixed inset-0 bg-black/60 z-50 flex items-center justify-center p-4';
                modal.onclick = () => modal.classList.add('hidden');
                modal.innerHTML = `
                    <div class="bg-white dark:bg-gray-900 rounded-xl max-w-sm w-full p-5 shadow-2xl border border-gray-200 dark:border-gray-700" onclick="event.stopPropagation()">
                        <h3 class="font-bold text-sm mb-3"><i class="fa-solid fa-palette text-blue-600 mr-1"></i> ${this.t('Cor & Borda da Página', 'Page Color & Border')}</h3>
                        <div class="space-y-3 text-xs">
                            <div>
                                <label class="block font-semibold mb-1">${this.t('Cor da Folha', 'Page Color')}</label>
                                <input type="color" id="wpdColor" value="${escHtml(this.pageBgColor)}" class="w-full h-9 rounded cursor-pointer border">
                            </div>
                            <div>
                                <label class="block font-semibold mb-1">${this.t('Borda da Página', 'Page Border')}</label>
                                <select id="wpdBorder" class="w-full border rounded px-2 py-1.5 dark:bg-gray-800 dark:border-gray-700">
                                    <option value="none">${this.t('Sem borda', 'None')}</option>
                                    <option value="simple">${this.t('Simples (Azul/Cinza)', 'Simple Line')}</option>
                                    <option value="double">${this.t('Borda Dupla Formal', 'Double Formal')}</option>
                                </select>
                            </div>
                        </div>
                        <div class="mt-4 flex justify-end gap-2">
                            <button onclick="document.getElementById('wordPageDesignModal').classList.add('hidden')" class="px-3 py-1.5 rounded text-xs border">Cancelar</button>
                            <button onclick="WordPro.applyPageDesign()" class="px-4 py-1.5 rounded text-xs font-bold bg-blue-600 text-white">Aplicar</button>
                        </div>
                    </div>`;
                document.body.appendChild(modal);
            }
            document.getElementById('wpdColor').value = this.pageBgColor;
            document.getElementById('wpdBorder').value = this.pageBorderStyle;
            modal.classList.remove('hidden');
        },

        applyPageDesign() {
            this.pageBgColor = document.getElementById('wpdColor').value || '#ffffff';
            this.pageBorderStyle = document.getElementById('wpdBorder').value || 'none';
            this.saveMetaToLocal();
            this.applyVisualDecorations();
            document.getElementById('wordPageDesignModal').classList.add('hidden');
        },

        applyVisualDecorations() {
            document.querySelectorAll('#pagesContainer .word-page').forEach(p => {
                p.style.backgroundColor = this.pageBgColor || '#ffffff';
                if (this.pageBorderStyle === 'simple') p.style.outline = '2px solid #94a3b8';
                else if (this.pageBorderStyle === 'double') p.style.outline = '4px double #185abd';
                else p.style.outline = '';

                p.querySelectorAll('.word-watermark').forEach(w => w.remove());
                if (this.watermarkText) {
                    const wm = document.createElement('div');
                    wm.className = 'word-watermark';
                    wm.textContent = this.watermarkText;
                    p.appendChild(wm);
                }
            });
        },

        // ---------- Floating TextBox, SVG Shapes & Equations ----------
        insertTextBox() {
            const page = this.getActivePage();
            if (!page) return;
            const box = document.createElement('div');
            box.className = 'word-float-box';
            box.style.cssText = 'position:absolute;left:120px;top:200px;width:240px;min-height:80px;border:1.5px dashed #185abd;background:rgba(255,255,255,0.95);padding:8px 10px;border-radius:6px;z-index:20;box-shadow:0 4px 12px rgba(0,0,0,0.08);cursor:move;';
            box.innerHTML = `<div contenteditable="true" class="outline-none text-xs" onmousedown="event.stopPropagation()" oninput="if(window.handleEditorInput)handleEditorInput()">${this.t('Caixa de texto flutuante...', 'Floating text box...')}</div>`;
            box.onmousedown = (ev) => {
                if (ev.target.isContentEditable) return;
                const x0 = parseFloat(box.style.left) || 120;
                const y0 = parseFloat(box.style.top) || 200;
                const sx = ev.clientX, sy = ev.clientY;
                const mv = (m) => {
                    box.style.left = Math.max(0, x0 + (m.clientX - sx)) + 'px';
                    box.style.top = Math.max(0, y0 + (m.clientY - sy)) + 'px';
                };
                const up = () => {
                    window.removeEventListener('mousemove', mv);
                    window.removeEventListener('mouseup', up);
                };
                window.addEventListener('mousemove', mv);
                window.addEventListener('mouseup', up);
            };
            page.appendChild(box);
        },

        openShapesModal() {
            const shapes = [
                { id: 'rect', label: 'Retângulo', svg: '<svg width="160" height="70"><rect x="2" y="2" width="156" height="66" rx="4" fill="#dbeafe" stroke="#185abd" stroke-width="2"/></svg>' },
                { id: 'circle', label: 'Elipse', svg: '<svg width="120" height="80"><ellipse cx="60" cy="40" rx="56" ry="36" fill="#fef3c7" stroke="#d97706" stroke-width="2"/></svg>' },
                { id: 'arrow', label: 'Seta', svg: '<svg width="160" height="50"><polygon points="4,15 110,15 110,4 156,25 110,46 110,35 4,35" fill="#dcfce7" stroke="#059669" stroke-width="2"/></svg>' },
                { id: 'callout', label: 'Destaque', svg: '<svg width="180" height="70"><rect x="2" y="2" width="176" height="56" rx="10" fill="#f3e8ff" stroke="#7c3aed" stroke-width="2"/></svg>' }
            ];
            let modal = document.getElementById('wordShapesModal');
            if (!modal) {
                modal = document.createElement('div');
                modal.id = 'wordShapesModal';
                modal.className = 'fixed inset-0 bg-black/60 z-50 flex items-center justify-center p-4';
                modal.onclick = () => modal.classList.add('hidden');
                modal.innerHTML = `
                    <div class="bg-white dark:bg-gray-900 rounded-xl max-w-sm w-full p-5 shadow-2xl border border-gray-200 dark:border-gray-700" onclick="event.stopPropagation()">
                        <h3 class="font-bold text-sm mb-3">${this.t('Inserir Forma SVG', 'Insert SVG Shape')}</h3>
                        <div class="grid grid-cols-2 gap-3" id="wordShapesGrid"></div>
                    </div>`;
                document.body.appendChild(modal);
                const grid = document.getElementById('wordShapesGrid');
                shapes.forEach(s => {
                    const b = document.createElement('button');
                    b.className = 'p-3 border rounded-lg hover:border-blue-500 flex flex-col items-center gap-1 text-xs';
                    b.innerHTML = `${s.svg}<span>${s.label}</span>`;
                    b.onclick = () => {
                        this.insertHtmlAtCursor(`<div class="my-2 inline-block">${s.svg}</div><p></p>`);
                        modal.classList.add('hidden');
                    };
                    grid.appendChild(b);
                });
            }
            modal.classList.remove('hidden');
        },

        openEquationModal() {
            let modal = document.getElementById('wordEqModal');
            if (!modal) {
                modal = document.createElement('div');
                modal.id = 'wordEqModal';
                modal.className = 'fixed inset-0 bg-black/60 z-50 flex items-center justify-center p-4';
                modal.onclick = () => modal.classList.add('hidden');
                modal.innerHTML = `
                    <div class="bg-white dark:bg-gray-900 rounded-xl max-w-md w-full p-5 shadow-2xl border border-gray-200 dark:border-gray-700" onclick="event.stopPropagation()">
                        <h3 class="font-bold text-sm mb-2 flex items-center gap-2"><i class="fa-solid fa-square-root-variable text-purple-600"></i> ${this.t('Editor de Equações', 'Equation Composer')}</h3>
                        <div class="flex flex-wrap gap-1 mb-2">
                            ${['α','β','θ','π','Δ','Σ','∫','√','≤','≥','≠','≈','∞','×','÷','±','²','³'].map(sym => `<button type="button" onclick="document.getElementById('wordEqInput').value+='${sym}'" class="px-2 py-1 border rounded text-xs hover:bg-gray-100 dark:hover:bg-gray-800">${sym}</button>`).join('')}
                        </div>
                        <div class="flex flex-wrap gap-1.5 mb-2 text-[11px]">
                            <button type="button" onclick="document.getElementById('wordEqInput').value='x = (-b ± √(b² - 4ac)) / 2a'" class="px-2 py-0.5 bg-purple-100 text-purple-800 rounded">Bhaskara</button>
                            <button type="button" onclick="document.getElementById('wordEqInput').value='∫₀¹ f(x) dx = F(1) - F(0)'" class="px-2 py-0.5 bg-purple-100 text-purple-800 rounded">Integral</button>
                            <button type="button" onclick="document.getElementById('wordEqInput').value='Σᵢ₌₁ⁿ (xᵢ - μ)² / n'" class="px-2 py-0.5 bg-purple-100 text-purple-800 rounded">Variância</button>
                        </div>
                        <input id="wordEqInput" class="w-full border rounded px-3 py-2 text-sm font-serif dark:bg-gray-800 dark:border-gray-700" value="x = (-b ± √(b² - 4ac)) / 2a">
                        <div class="mt-4 flex justify-end gap-2">
                            <button onclick="document.getElementById('wordEqModal').classList.add('hidden')" class="px-3 py-1.5 rounded text-xs border">Cancelar</button>
                            <button onclick="WordPro.confirmInsertEquation()" class="px-4 py-1.5 rounded text-xs font-bold bg-purple-600 text-white">Inserir Equação</button>
                        </div>
                    </div>`;
                document.body.appendChild(modal);
            }
            modal.classList.remove('hidden');
        },

        confirmInsertEquation() {
            const val = document.getElementById('wordEqInput').value.trim();
            if (val) {
                this.insertHtmlAtCursor(`<span class="word-equation" style="font-family:'Times New Roman',serif;font-style:italic;background:#f8fafc;border:1px solid #e2e8f0;padding:2px 8px;border-radius:4px;display:inline-block;">${escHtml(val)}</span> `);
            }
            document.getElementById('wordEqModal').classList.add('hidden');
        },

        // ---------- Mail Merge (Mala Direta) ----------
        openMailMergeModal() {
            let modal = document.getElementById('wordMailMergeModal');
            if (!modal) {
                modal = document.createElement('div');
                modal.id = 'wordMailMergeModal';
                modal.className = 'fixed inset-0 bg-black/60 z-50 flex items-center justify-center p-4';
                modal.onclick = () => modal.classList.add('hidden');
                modal.innerHTML = `
                    <div class="bg-white dark:bg-gray-900 rounded-xl max-w-2xl w-full p-5 shadow-2xl border border-gray-200 dark:border-gray-700" onclick="event.stopPropagation()">
                        <div class="flex items-center justify-between mb-3">
                            <h3 class="font-bold text-sm flex items-center gap-2"><i class="fa-solid fa-envelope-open-text text-blue-600"></i> ${this.t('Mala Direta (Mail Merge)', 'Mail Merge')}</h3>
                            <button onclick="document.getElementById('wordMailMergeModal').classList.add('hidden')" class="text-gray-400">✕</button>
                        </div>
                        <p class="text-xs text-gray-500 mb-2">${this.t('Use marcadores como {{nome}}, {{empresa}}, {{cargo}} no documento e cole um CSV ou envie um arquivo:', 'Use placeholders like {{name}}, {{company}} in the document and paste CSV below:')}</p>
                        <textarea id="wmmCsvInput" rows="5" class="w-full border rounded p-2 text-xs font-mono dark:bg-gray-800 dark:border-gray-700 mb-2">nome,empresa,cargo
Ana Paula,4U Labs,Diretora
Carlos Eduardo,Grupo Alpha,Gerente</textarea>
                        <div class="flex items-center gap-2 mb-3 text-xs">
                            <button onclick="WordPro.previewMailMerge()" class="px-3 py-1.5 bg-blue-100 text-blue-800 rounded font-bold">Pré-visualizar Registro</button>
                            <button onclick="WordPro.generateMailMergeDocument()" class="px-3 py-1.5 bg-blue-600 text-white rounded font-bold">Gerar Documento Mesclado (${this.t('Todas Páginas', 'All Records')})</button>
                            <button onclick="WordPro.insertHtmlAtCursor('{{nome}}')" class="px-2 py-1 border rounded text-[11px]">+ {{nome}}</button>
                        </div>
                        <div id="wmmPreviewBox" class="p-3 border rounded bg-gray-50 dark:bg-gray-800 text-xs max-h-40 overflow-y-auto"></div>
                    </div>`;
                document.body.appendChild(modal);
            }
            modal.classList.remove('hidden');
        },

        previewMailMerge() {
            const csv = document.getElementById('wmmCsvInput').value;
            this._mailMergeRows = this.parseCsvRecords(csv);
            const box = document.getElementById('wmmPreviewBox');
            if (!this._mailMergeRows.length) {
                box.textContent = this.t('Nenhum registro válido encontrado no CSV.', 'No valid rows in CSV.');
                return;
            }
            const baseHtml = global.WordPaginator ? global.WordPaginator.getFullHtmlContent() : '';
            const merged = this.applyMailMergeTemplate(baseHtml, this._mailMergeRows[0]);
            box.innerHTML = `<div class="text-[11px] font-bold text-emerald-700 mb-1">Registro 1 de ${this._mailMergeRows.length}:</div>${merged}`;
        },

        generateMailMergeDocument() {
            const csv = document.getElementById('wmmCsvInput').value;
            const rows = this.parseCsvRecords(csv);
            if (!rows.length || !global.WordPaginator) return;
            const template = global.WordPaginator.getFullHtmlContent();
            const container = document.getElementById('pagesContainer');
            if (!container) return;
            container.innerHTML = '';
            rows.forEach((row, idx) => {
                const page = global.WordPaginator.createPageElement(idx + 1);
                page.querySelector('.page-body-zone').innerHTML = this.applyMailMergeTemplate(template, row);
                container.appendChild(page);
                global.WordPaginator.bindPageEvents(page);
            });
            global.WordPaginator.updatePageNumbers();
            this.applyVisualDecorations();
            if (global.handleEditorInput) global.handleEditorInput();
            document.getElementById('wordMailMergeModal').classList.add('hidden');
            this.toast(`✉️ ${rows.length} ${this.t('cartas/documentos gerados!', 'merged documents generated!')}`);
        },

        // ---------- OfficeCloud Sync ----------
        getPayload() {
            const titleEl = document.getElementById('docTitleInput');
            return {
                title: (titleEl && titleEl.value.trim()) || 'Documento',
                html: global.WordPaginator ? global.WordPaginator.getFullHtmlContent() : '',
                meta: {
                    headerText: global.WordPaginator ? global.WordPaginator.headerText : '',
                    footerText: global.WordPaginator ? global.WordPaginator.footerText : '',
                    differentFirstPage: global.WordPaginator ? !!global.WordPaginator.differentFirstPage : false,
                    watermarkText: this.watermarkText,
                    pageBgColor: this.pageBgColor,
                    pageBorderStyle: this.pageBorderStyle,
                    comments: this.comments,
                    citations: this.citations
                }
            };
        },

        loadCloudPayload(data, docId = null) {
            if (!data) return;
            if (docId) this.cloudDocId = docId;
            if (data.title && document.getElementById('docTitleInput')) {
                document.getElementById('docTitleInput').value = data.title;
                document.title = `${data.title} - WordClone Pro`;
            }
            if (data.meta) {
                this.comments = Array.isArray(data.meta.comments) ? data.meta.comments : [];
                this.citations = Array.isArray(data.meta.citations) ? data.meta.citations : [];
                this.watermarkText = data.meta.watermarkText || '';
                this.pageBgColor = data.meta.pageBgColor || '#ffffff';
                this.pageBorderStyle = data.meta.pageBorderStyle || 'none';
                if (global.WordPaginator) {
                    if (data.meta.headerText !== undefined) global.WordPaginator.headerText = data.meta.headerText;
                    if (data.meta.footerText !== undefined) global.WordPaginator.footerText = data.meta.footerText;
                    if (global.WordPaginator.setDifferentFirstPage) {
                        global.WordPaginator.setDifferentFirstPage(!!data.meta.differentFirstPage);
                    }
                }
            }
            if (data.html !== undefined && global.WordPaginator) {
                const container = document.getElementById('pagesContainer');
                if (container) {
                    container.innerHTML = '';
                    const first = global.WordPaginator.createPageElement(1);
                    first.querySelector('.page-body-zone').innerHTML = data.html;
                    container.appendChild(first);
                    global.WordPaginator.bindPageEvents(first);
                    global.WordPaginator.checkPagination();
                }
            }
            this.applyVisualDecorations();
            this.renderCommentsSidebar();
            if (global.handleEditorInput) global.handleEditorInput();
        },

        openCloudManager() {
            if (!global.OfficeCloud) return;
            global.OfficeCloud.openManagerModal({
                appType: 'word',
                getCurrentTitle: () => (document.getElementById('docTitleInput') && document.getElementById('docTitleInput').value) || 'Documento',
                getCurrentData: () => this.getPayload(),
                onSaveComplete: (doc) => { if (doc && doc.id) this.cloudDocId = doc.id; },
                onOpenDoc: (doc) => this.loadCloudPayload(doc.data, doc.id)
            });
        }
    };

    if (typeof module !== 'undefined' && module.exports) {
        module.exports = WordPro;
    }
    global.WordPro = WordPro;
})(typeof window !== 'undefined' ? window : globalThis);
