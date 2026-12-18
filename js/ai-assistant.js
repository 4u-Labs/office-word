/**
 * WordClone - Módulo de Inteligência Artificial Copilot (100% Gratuito via IA Local)
 * - Prompt-to-Document: Minutas, contratos, relatórios e ofícios
 * - Assistente Editorial: Correção ortográfica, Mudar Tom, Expandir e Resumir em Tópicos
 * - Suporta IA Local Instantânea (padrão offline), IA Neural Local WebGPU no PC e Nuvem opcional
 */

const WordAiAssistant = {
  API_URL: 'api/ai.php',
  activeSelectionRange: null,
  activeSelectedText: '',
  floatingToolbar: null,

  getCore() {
    return window.OfficeLocalAICore;
  },

  init() {
    this.createPromptToDocModal();
    this.createEditorialModal();
    this.createFloatingPill();
    this.bindEvents();
  },

  bindEvents() {
    document.addEventListener('mouseup', () => {
      setTimeout(() => this.checkTextSelection(), 50);
    });

    document.addEventListener('mousedown', (e) => {
      if (this.floatingToolbar && !this.floatingToolbar.contains(e.target)) {
        if (!e.target.closest('.page-body-zone')) {
          this.hideFloatingPill();
        }
      }
    });

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        this.closePromptModal();
        this.closeEditorialModal();
        this.hideFloatingPill();
      }
    });
  },

  /* ==========================================================================
     1. FLOATING AI SELECTION PILL
     ========================================================================== */
  createFloatingPill() {
    if (this.floatingToolbar) return;

    const pill = document.createElement('div');
    pill.id = 'aiFloatingPill';
    pill.className = 'ai-floating-pill hidden';
    pill.innerHTML = `
      <div class="ai-pill-brand">
        <i class="fa-solid fa-wand-magic-sparkles text-blue-600"></i>
        <span>IA Local Grátis</span>
      </div>
      <div class="ai-pill-divider"></div>
      <button type="button" class="ai-pill-btn" onclick="WordAiAssistant.quickAction('proofread')" title="Corrigir Gramática e Ortografia">
        <i class="fa-solid fa-spell-check text-emerald-600"></i> Corrigir
      </button>
      <div class="ai-pill-dropdown-wrap">
        <button type="button" class="ai-pill-btn" onclick="WordAiAssistant.toggleToneMenu(this)" title="Mudar Tom do Texto">
          <i class="fa-solid fa-masks-theater text-indigo-600"></i> Tom <i class="fa-solid fa-chevron-down text-[8px] ml-0.5"></i>
        </button>
        <div id="aiToneMiniMenu" class="ai-tone-mini-menu hidden">
          <button type="button" onclick="WordAiAssistant.quickAction('change_tone', 'formal')">👔 Formal / Corporativo</button>
          <button type="button" onclick="WordAiAssistant.quickAction('change_tone', 'academic')">🎓 Acadêmico (ABNT)</button>
          <button type="button" onclick="WordAiAssistant.quickAction('change_tone', 'commercial')">💼 Comercial / Negócios</button>
          <button type="button" onclick="WordAiAssistant.quickAction('change_tone', 'concise')">⚡ Ultra Conciso</button>
          <button type="button" onclick="WordAiAssistant.quickAction('change_tone', 'persuasive')">🎯 Persuasivo / Vendas</button>
        </div>
      </div>
      <button type="button" class="ai-pill-btn" onclick="WordAiAssistant.quickAction('expand')" title="Expandir Parágrafo">
        <i class="fa-solid fa-arrow-up-right-and-arrow-down-left-from-center text-amber-600"></i> Expandir
      </button>
      <button type="button" class="ai-pill-btn" onclick="WordAiAssistant.quickAction('summarize')" title="Resumir em Tópicos">
        <i class="fa-solid fa-list-check text-purple-600"></i> Resumir
      </button>
    `;

    document.body.appendChild(pill);
    this.floatingToolbar = pill;
  },

  checkTextSelection() {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) {
      this.hideFloatingPill();
      return;
    }

    const text = sel.toString().trim();
    if (text.length < 3) {
      this.hideFloatingPill();
      return;
    }

    const range = sel.getRangeAt(0);
    const container = range.commonAncestorContainer;
    const bodyZone = (container.nodeType === Node.ELEMENT_NODE ? container : container.parentElement).closest('.page-body-zone');

    if (!bodyZone) {
      this.hideFloatingPill();
      return;
    }

    this.activeSelectionRange = range.cloneRange();
    this.activeSelectedText = text;

    const rect = range.getBoundingClientRect();
    if (rect.width === 0 || rect.height === 0) return;

    this.floatingToolbar.style.top = `${Math.max(10, rect.top + window.scrollY - 44)}px`;
    this.floatingToolbar.style.left = `${Math.max(10, rect.left + window.scrollX + (rect.width / 2) - 180)}px`;
    this.floatingToolbar.classList.remove('hidden');
  },

  hideFloatingPill() {
    if (this.floatingToolbar) {
      this.floatingToolbar.classList.add('hidden');
      const toneMenu = document.getElementById('aiToneMiniMenu');
      if (toneMenu) toneMenu.classList.add('hidden');
    }
  },

  toggleToneMenu() {
    const menu = document.getElementById('aiToneMiniMenu');
    if (menu) menu.classList.toggle('hidden');
  },

  /* ==========================================================================
     2. PROMPT-TO-DOCUMENT
     ========================================================================== */
  getLang() {
    if (typeof currentLang !== 'undefined') return currentLang;
    return localStorage.getItem('officeclone_lang') || localStorage.getItem('office_lang') || localStorage.getItem('word_lang') || 'pt';
  },

  createPromptToDocModal() {
    if (document.getElementById('promptToDocModal')) return;

    const modal = document.createElement('div');
    modal.id = 'promptToDocModal';
    modal.className = 'ai-modal-backdrop hidden';
    modal.innerHTML = `
      <div class="ai-modal-box">
        <div class="ai-modal-header">
          <div class="flex items-center gap-2.5">
            <div class="w-8 h-8 rounded-lg bg-gradient-to-tr from-blue-600 to-indigo-600 flex items-center justify-center text-white shadow-md shadow-blue-500/30">
              <i class="fa-solid fa-wand-magic-sparkles"></i>
            </div>
            <div>
              <h3 class="font-bold text-gray-900 dark:text-white leading-tight">Prompt-to-Document</h3>
              <p class="text-[11px] text-gray-500 dark:text-gray-400">
                <span data-lang="pt">Geração inteligente de minutas, contratos e ofícios completos</span>
                <span data-lang="en">AI-driven generation of contracts, agreements, and official documents</span>
              </p>
            </div>
          </div>
          <button type="button" class="ai-modal-close" onclick="WordAiAssistant.closePromptModal()">✕</button>
        </div>

        <div class="ai-modal-body" id="wordAiPromptBody">
          <label class="block text-xs font-bold text-gray-700 dark:text-gray-300 mb-1.5">
            <span data-lang="pt">Descreva o documento que deseja que a IA elabore:</span>
            <span data-lang="en">Describe the document you want the AI to draft:</span>
          </label>
          <textarea id="aiPromptInput" rows="4" class="ai-textarea" placeholder="Ex: Contrato de prestação de serviços de desenvolvimento com prazo de 6 meses, pagamentos por marco e sigilo..."></textarea>

          <!-- Chips de Sugestões Rápidas -->
          <div class="mt-2.5">
            <span class="text-[11px] font-bold text-gray-500 block mb-1.5">
              <span data-lang="pt">💡 Sugestões Rápidas:</span>
              <span data-lang="en">💡 Quick Suggestions:</span>
            </span>
            <div data-lang="pt" class="flex flex-wrap gap-1.5">
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">🚗 Contrato de Compra e Venda de Veículo</button>
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">💼 Contrato de Prestação de Serviços</button>
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">🤝 Acordo de Confidencialidade (NDA)</button>
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">📜 Procuração Ad Judicia Plenos Poderes</button>
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">🏢 Ata de Reunião com Deliberações</button>
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">📊 Relatório Técnico de Auditoria</button>
            </div>
            <div data-lang="en" class="flex flex-wrap gap-1.5">
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">🚗 Vehicle Purchase & Sale Agreement</button>
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">💼 Master Services Agreement (MSA)</button>
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">🤝 Non-Disclosure Agreement (NDA)</button>
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">📜 General Power of Attorney</button>
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">🏢 Board Meeting Minutes & Resolutions</button>
              <button type="button" class="ai-chip" onclick="WordAiAssistant.useChip(this)">📊 Technical & Compliance Audit Report</button>
            </div>
          </div>

          <div class="grid grid-cols-2 gap-3 mt-4 pt-3 border-t border-gray-200 dark:border-gray-800">
            <div>
              <label class="block text-[11px] font-bold text-gray-600 dark:text-gray-400 mb-1">
                <span data-lang="pt">Tom de Escrita:</span>
                <span data-lang="en">Writing Tone:</span>
              </label>
              <select id="aiPromptTone" class="ai-select">
                <option value="formal">Formal / Corporate</option>
                <option value="commercial">Commercial / Executive</option>
                <option value="academic">Academic / Scholarly</option>
              </select>
            </div>
            <div>
              <label class="block text-[11px] font-bold text-gray-600 dark:text-gray-400 mb-1">
                <span data-lang="pt">Destino no Editor:</span>
                <span data-lang="en">Editor Target:</span>
              </label>
              <select id="aiPromptTarget" class="ai-select">
                <option value="replace">Substituir / Replace document</option>
                <option value="append">Inserir ao final / Append to end</option>
              </select>
            </div>
          </div>
        </div>

        <div class="ai-modal-footer">
          <button type="button" class="ai-btn-secondary" onclick="WordAiAssistant.closePromptModal()">
            <span data-lang="pt">Cancelar</span>
            <span data-lang="en">Cancel</span>
          </button>
          <button type="button" id="btnGeneratePromptDoc" class="ai-btn-primary" onclick="WordAiAssistant.executeGenerateDocument()">
            <i class="fa-solid fa-sparkles mr-1.5"></i>
            <span data-lang="pt">Gerar Documento Completo</span>
            <span data-lang="en">Generate Full Document</span>
          </button>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    const c = this.getCore();
    const body = modal.querySelector('#wordAiPromptBody');
    if (c && body) c.mountEngineBar(body, this.getLang(), true, 'prepend');
  },

  openPromptModal() {
    this.createPromptToDocModal();
    const modal = document.getElementById('promptToDocModal');
    modal.classList.remove('hidden');
    const c = this.getCore();
    if (c) c.syncAllSelectors(c.getEngineMode(), this.getLang());
    const input = document.getElementById('aiPromptInput');
    setTimeout(() => input.focus(), 100);
  },

  closePromptModal() {
    const modal = document.getElementById('promptToDocModal');
    if (modal) modal.classList.add('hidden');
  },

  useChip(btn) {
    const isEn = this.getLang() === 'en';
    const text = btn.innerText.replace(/^[^\s]+\s*/, '');
    const input = document.getElementById('aiPromptInput');
    if (isEn) {
      input.value = `${text}, comprehensive and detailed, specifying parties qualification, scope of work, obligations, payment terms, confidentiality, termination clause, and governing law.`;
    } else {
      input.value = `${text} completo, contendo qualificação das partes, objeto detalhado, obrigações, valores/prazos, cláusula de rescisão e foro oficial.`;
    }
    input.focus();
  },

  async executeGenerateDocument() {
    const prompt = document.getElementById('aiPromptInput')?.value.trim();
    if (!prompt) {
      alert('Por favor, descreva o documento que deseja gerar.');
      return;
    }

    const tone = document.getElementById('aiPromptTone')?.value || 'formal';
    const target = document.getElementById('aiPromptTarget')?.value || 'replace';
    const btn = document.getElementById('btnGeneratePromptDoc');
    const c = this.getCore();
    const mode = c ? c.getEngineMode() : 'local-fast';
    const lang = this.getLang();

    btn.disabled = true;
    btn.innerHTML = mode === 'cloud'
      ? '<i class="fa-solid fa-circle-notch fa-spin mr-1.5"></i> Gerando com Groq Cloud...'
      : '<i class="fa-solid fa-circle-notch fa-spin mr-1.5"></i> Gerando Minuta Localmente...';

    try {
      let res = null;
      let fallbackNotice = '';
      if (mode === 'cloud') {
        try {
          res = await this.callApi('generate_document', { prompt, tone });
        } catch (err) {
          res = window.WordLocalAI.generateDocument(prompt, tone, lang);
          fallbackNotice = lang === 'en'
            ? `ℹ️ Cloud API unavailable (${c ? c.formatFallbackReason(err, lang) : 'offline'}). Generated with Instant Local AI!`
            : `ℹ️ API em Nuvem indisponível (${c ? c.formatFallbackReason(err, lang) : 'offline'}). Documento gerado com IA Local Instantânea!`;
        }
      } else {
        res = window.WordLocalAI.generateDocument(prompt, tone, lang);
      }

      if (!res || !res.html) {
        throw new Error('Não foi possível gerar o documento.');
      }

      const safeHtml = c ? c.sanitizeHtml(res.html) : res.html;
      if (target === 'replace') {
        if (window.loadContentIntoPages) {
          window.loadContentIntoPages(safeHtml);
        } else {
          const body = document.querySelector('.page-body-zone');
          if (body) body.innerHTML = safeHtml;
        }
      } else {
        const lastBody = Array.from(document.querySelectorAll('.page-body-zone')).pop();
        if (lastBody) {
          lastBody.innerHTML += '<div style="margin-top: 24px; border-top: 1px dashed #cbd5e1; padding-top: 24px;"></div>' + safeHtml;
        }
      }

      if (res.title) {
        const titleInput = document.getElementById('docTitleInput');
        if (titleInput) titleInput.value = res.title;
        document.title = `${res.title} - WordClone Pro`;
      }

      this.closePromptModal();
      this.showToast(fallbackNotice || (mode === 'cloud'
        ? (lang === 'en' ? '☁️ Document generated with Groq Cloud AI!' : '☁️ Documento gerado com IA Groq Cloud!')
        : (lang === 'en' ? '⚡ Document generated free with Fast Local AI!' : '⚡ Documento gerado grátis com IA Local Rápida!')));

      if (window.handleEditorInput) window.handleEditorInput();
      if (window.WordPaginator) setTimeout(() => WordPaginator.checkPagination(), 100);
    } catch (err) {
      alert('Erro ao gerar documento: ' + err.message);
    } finally {
      btn.disabled = false;
      btn.innerHTML = '<i class="fa-solid fa-sparkles mr-1.5"></i><span data-lang="pt">Gerar Documento Completo</span><span data-lang="en">Generate Full Document</span>';
    }
  },

  /* ==========================================================================
     3. ASSISTENTE EDITORIAL & PREVIEW MODAL
     ========================================================================== */
  createEditorialModal() {
    let modal = document.getElementById('aiEditorialModal');
    if (modal) return;

    modal = document.createElement('div');
    modal.id = 'aiEditorialModal';
    modal.className = 'ai-modal-backdrop hidden';
    modal.innerHTML = `
      <div class="ai-modal-box max-w-2xl">
        <div class="ai-modal-header">
          <div class="flex items-center gap-2.5">
            <div class="w-8 h-8 rounded-lg bg-emerald-600 flex items-center justify-center text-white shadow-md shadow-emerald-500/30">
              <i class="fa-solid fa-pen-nib"></i>
            </div>
            <div>
              <h3 id="editorialModalTitle" class="font-bold text-gray-900 dark:text-white leading-tight">Assistente Editorial IA</h3>
              <p id="editorialModalSub" class="text-[11px] text-gray-500 dark:text-gray-400">Revisão e aprimoramento contextual</p>
            </div>
          </div>
          <button type="button" class="ai-modal-close" onclick="WordAiAssistant.closeEditorialModal()">✕</button>
        </div>

        <div class="ai-modal-body" id="wordEditorialBody">
          <div class="grid grid-cols-1 md:grid-cols-2 gap-3 mb-3">
            <div>
              <span class="text-[11px] font-bold text-gray-500 block mb-1">Original:</span>
              <div id="editorialOriginalView" class="p-3 bg-gray-50 dark:bg-gray-900/60 border border-gray-200 dark:border-gray-800 rounded-lg text-xs leading-relaxed max-h-56 overflow-y-auto select-text"></div>
            </div>
            <div>
              <span class="text-[11px] font-bold text-emerald-600 dark:text-emerald-400 block mb-1">Versão Aprimorada pela IA:</span>
              <div id="editorialResultView" class="p-3 bg-emerald-50/50 dark:bg-emerald-950/20 border border-emerald-300 dark:border-emerald-800 rounded-lg text-xs leading-relaxed max-h-56 overflow-y-auto select-text font-medium text-gray-900 dark:text-gray-100"></div>
            </div>
          </div>

          <div id="editorialSummaryBox" class="p-2.5 bg-blue-50 dark:bg-blue-950/30 border border-blue-200 dark:border-blue-800 rounded-lg text-xs text-blue-700 dark:text-blue-300 flex items-center gap-2">
            <i class="fa-solid fa-circle-info"></i>
            <span id="editorialSummaryText">Revisão concluída com sucesso.</span>
          </div>
        </div>

        <div class="ai-modal-footer">
          <button type="button" class="ai-btn-secondary" onclick="WordAiAssistant.closeEditorialModal()">Descartar</button>
          <button type="button" id="btnApplyEditorial" class="ai-btn-primary" onclick="WordAiAssistant.applyEditorialResult()">
            <i class="fa-solid fa-check mr-1.5"></i> Substituir no Documento
          </button>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    const c = this.getCore();
    const body = modal.querySelector('#wordEditorialBody');
    if (c && body) c.mountEngineBar(body, this.getLang(), true, 'prepend');
  },

  openEditorialModal(title, sub, originalText, resultHtml, summary = '') {
    this.createEditorialModal();
    const c = this.getCore();
    const safeHtml = c ? c.sanitizeHtml(resultHtml) : resultHtml;

    document.getElementById('editorialModalTitle').textContent = title;
    document.getElementById('editorialModalSub').textContent = sub;
    document.getElementById('editorialOriginalView').textContent = originalText;
    document.getElementById('editorialResultView').innerHTML = safeHtml;

    const summaryBox = document.getElementById('editorialSummaryBox');
    if (summary) {
      summaryBox.classList.remove('hidden');
      document.getElementById('editorialSummaryText').textContent = summary;
    } else {
      summaryBox.classList.add('hidden');
    }

    this.pendingReplacementHtml = safeHtml;
    document.getElementById('aiEditorialModal').classList.remove('hidden');
    if (c) c.syncAllSelectors(c.getEngineMode(), this.getLang());
  },

  closeEditorialModal() {
    const modal = document.getElementById('aiEditorialModal');
    if (modal) modal.classList.add('hidden');
    this.pendingReplacementHtml = null;
  },

  applyEditorialResult() {
    if (!this.pendingReplacementHtml) return;

    if (this.activeSelectionRange) {
      this.activeSelectionRange.deleteContents();
      const tempDiv = document.createElement('div');
      tempDiv.innerHTML = this.pendingReplacementHtml;

      const frag = document.createDocumentFragment();
      while (tempDiv.firstChild) {
        frag.appendChild(tempDiv.firstChild);
      }
      this.activeSelectionRange.insertNode(frag);
    } else {
      const firstBody = document.querySelector('.page-body-zone');
      if (firstBody) firstBody.innerHTML = this.pendingReplacementHtml;
    }

    this.closeEditorialModal();
    this.showToast('✓ Texto aprimorado inserido com sucesso!');

    if (window.handleEditorInput) window.handleEditorInput();
    if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
  },

  /* ==========================================================================
     4. AÇÕES RÁPIDAS (Corrigir, Tom, Expandir, Resumir)
     ========================================================================== */
  getAuthToken() {
    if (window.GoogleAuth && window.GoogleAuth.token) {
      return window.GoogleAuth.token;
    }
    if (window.GoogleAuth && window.GoogleAuth.currentUser && window.GoogleAuth.currentUser.token) {
      return window.GoogleAuth.currentUser.token;
    }
    const storedToken = localStorage.getItem('user_token');
    if (storedToken && !storedToken.startsWith('{')) {
      return storedToken;
    }
    try {
      const stored = localStorage.getItem('user_profile') || localStorage.getItem('wordclone_user_profile');
      if (stored) {
        const u = JSON.parse(stored);
        if (u.token) return u.token;
      }
    } catch (e) {}
    return '';
  },

  async quickAction(actionType, extraParam = null) {
    this.hideFloatingPill();

    let textToProcess = this.activeSelectedText;
    if (!textToProcess) {
      const sel = window.getSelection();
      textToProcess = sel ? sel.toString().trim() : '';
    }
    if (!textToProcess) {
      const activeEl = document.activeElement;
      const block = activeEl ? activeEl.closest('p, div, blockquote, li') : null;
      if (block) {
        textToProcess = block.innerText.trim();
        const r = document.createRange();
        r.selectNodeContents(block);
        this.activeSelectionRange = r;
      }
    }

    if (!textToProcess) {
      alert('Por favor, selecione um texto ou posicione o cursor dentro do parágrafo que deseja processar.');
      return;
    }

    const c = this.getCore();
    const mode = c ? c.getEngineMode() : 'local-fast';
    const lang = this.getLang();
    this.showToast('⏳ IA Local processando texto...');

    const runLocalAction = () => {
      if (actionType === 'proofread') return window.WordLocalAI.proofread(textToProcess, lang);
      if (actionType === 'change_tone') return window.WordLocalAI.changeTone(textToProcess, extraParam || 'formal', lang);
      if (actionType === 'expand') return window.WordLocalAI.expand(textToProcess, lang);
      return window.WordLocalAI.summarize(textToProcess, lang);
    };

    try {
      let res = null;
      if (mode === 'cloud') {
        try {
          res = await this.callApi(actionType, actionType === 'change_tone' ? { text: textToProcess, tone: extraParam || 'formal' } : { text: textToProcess });
        } catch (_) {
          res = runLocalAction();
        }
      } else {
        res = runLocalAction();
      }

      if (actionType === 'proofread') {
        this.openEditorialModal(
          'Correção Gramatical & Ortográfica',
          'Norma culta e revisão gratuita no navegador',
          textToProcess,
          res.correctedHtml || `<p>${c.escapeHtml(res.correctedText || '')}</p>`,
          res.summary || `${res.changesCount || 0} ajustes aplicados.`
        );
      } else if (actionType === 'change_tone') {
        const toneLabels = {
          formal: 'Formal / Corporativo',
          academic: 'Acadêmico (Padrão ABNT)',
          commercial: 'Comercial / Negócios',
          concise: 'Ultra Conciso',
          persuasive: 'Persuasivo / Vendas'
        };
        this.openEditorialModal(
          `Tom de Escrita: ${toneLabels[extraParam] || extraParam}`,
          'Adaptação de estilo (IA Local Gratuita)',
          textToProcess,
          res.resultHtml || `<p>${c.escapeHtml(res.resultText || '')}</p>`
        );
      } else if (actionType === 'expand') {
        this.openEditorialModal(
          'Parágrafo Expandido com IA',
          'Enriquecimento contextual gratuito',
          textToProcess,
          res.resultHtml || `<p>${c.escapeHtml(res.resultText || '')}</p>`
        );
      } else if (actionType === 'summarize') {
        this.openEditorialModal(
          'Resumo em Tópicos Executivos',
          'Síntese estruturada gratuita',
          textToProcess,
          res.summaryHtml || `<p>${c.escapeHtml(res.summaryText || '')}</p>`
        );
      }
    } catch (err) {
      console.warn('[WordAiAssistant] Erro:', err);
      alert('Erro na solicitação de IA: ' + err.message);
    }
  },

  async callApi(action, payload = {}) {
    const token = this.getAuthToken();
    const headers = { 'Content-Type': 'application/json' };
    if (token) headers['Authorization'] = `Bearer ${token}`;

    const res = await fetch(this.API_URL, {
      method: 'POST',
      headers,
      body: JSON.stringify({ action, lang: this.getLang(), ...payload })
    });

    const data = await this.getCore().parseApiJsonSafe(res);
    if (!res.ok || data.error) {
      throw new Error(data.error || 'Erro na resposta do servidor Groq Cloud.');
    }

    return data;
  },

  showToast(msg) {
    if (window.DocxExporter && window.DocxExporter.showToast) {
      window.DocxExporter.showToast(msg);
    } else if (window.WordTypography && typeof window.WordTypography.showToast === 'function') {
      window.WordTypography.showToast(msg);
    }
  }
};

window.WordAiAssistant = WordAiAssistant;
