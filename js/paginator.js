/**
 * WordClone - Módulo de Paginação A4 Real, Cabeçalho/Rodapé & Réguas Interativas
 * Padrão ABNT / Office 365
 */

const WordPaginator = {
  // Configurações e Dimensões A4 (96 DPI)
  PAGE_WIDTH: 794,   // 210mm em pixels
  PAGE_HEIGHT: 1123, // 297mm em pixels
  PIXELS_PER_CM: 37.795,

  // Presets de Margens
  MARGIN_PRESETS: {
    abnt: {
      name: 'ABNT',
      label: 'Margens ABNT (3cm Sup/Esq, 2cm Inf/Dir)',
      topCm: 3.0,
      leftCm: 3.0,
      bottomCm: 2.0,
      rightCm: 2.0,
      twips: { top: 1701, left: 1701, bottom: 1134, right: 1134 }
    },
    normal: {
      name: 'Normal',
      label: 'Margens Normais (2,54 cm)',
      topCm: 2.54,
      leftCm: 2.54,
      bottomCm: 2.54,
      rightCm: 2.54,
      twips: { top: 1440, left: 1440, bottom: 1440, right: 1440 }
    },
    narrow: {
      name: 'Estreita',
      label: 'Margens Estreitas (1,27 cm)',
      topCm: 1.27,
      leftCm: 1.27,
      bottomCm: 1.27,
      rightCm: 1.27,
      twips: { top: 720, left: 720, bottom: 720, right: 720 }
    }
  },

  currentPreset: 'abnt',
  headerText: 'WordClone Suite',
  footerText: '',
  differentFirstPage: false,
  isEditingHeaderFooter: false,
  paginationDebounce: null,

  setDifferentFirstPage(enabled) {
    this.differentFirstPage = !!enabled;
    this.updatePageNumbers();
  },

  init() {
    this.container = document.getElementById('pagesContainer');
    this.rulerBar = document.getElementById('rulerBar');
    
    // Configura margens iniciais
    this.applyMargins(this.currentPreset, false);

    // Inicializa Régua
    this.renderRuler();

    // Eventos globais de teclado
    document.addEventListener('keydown', (e) => {
      // Ctrl+Enter para quebra de página
      if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
        e.preventDefault();
        this.insertPageBreak();
      }
      // ESC para sair do modo de cabeçalho
      if (e.key === 'Escape' && this.isEditingHeaderFooter) {
        this.exitHeaderFooterMode();
      }
    });

    // Se houver apenas a página antiga (#wordEditor), migra para a estrutura multi-página
    this.migrateInitialContent();

    // Renderiza numerações iniciais
    this.updatePageNumbers();
  },

  /**
   * Converte o antigo #wordEditor em estrutura de folhas A4 paginadas
   */
  migrateInitialContent() {
    if (!this.container) return;

    const existingPages = this.container.querySelectorAll('.word-page');
    if (existingPages.length > 0 && existingPages[0].querySelector('.page-body-zone')) {
      existingPages.forEach(p => this.bindPageEvents(p));
      setTimeout(() => this.checkPagination(), 100);
      return;
    }

    const oldEditor = document.getElementById('wordEditor');
    const initialHtml = oldEditor ? oldEditor.innerHTML : `
      <h1 class="text-3xl font-extrabold mb-4 text-gray-900" style="color: #185abd;">Documento sem título</h1>
      <p class="mb-4">Este é o seu processador de texto <strong>WordClone</strong> na suíte OfficeClone. Você pode digitar textos com formatação completa, títulos, fontes, tabelas, imagens e exportar diretamente para arquivos .DOCX legítimos (Office Open XML)!</p>
      <p>Comece a digitar aqui...</p>
    `;

    this.container.innerHTML = '';
    
    // Cria a primeira página oficial A4
    const firstPage = this.createPageElement(1);
    const bodyZone = firstPage.querySelector('.page-body-zone');
    bodyZone.innerHTML = initialHtml;

    this.container.appendChild(firstPage);
    this.bindPageEvents(firstPage);

    // Executa verificação inicial de paginação
    setTimeout(() => this.checkPagination(), 100);
  },

  /**
   * Cria um elemento HTML de página A4
   */
  createPageElement(pageNum = 1) {
    const page = document.createElement('div');
    page.className = 'word-page';
    page.dataset.pageNumber = pageNum;

    page.innerHTML = `
      <!-- Cabeçalho A4 -->
      <div class="page-header-zone" title="Duplo clique para editar cabeçalho">
        <div class="page-header-content" contenteditable="false">${this.escapeHtml(this.headerText)}</div>
      </div>

      <!-- Corpo Útil da Página (Editável) -->
      <div class="page-body-zone" contenteditable="true" spellcheck="true"></div>

      <!-- Rodapé A4 -->
      <div class="page-footer-zone" title="Duplo clique para editar rodapé">
        <div class="page-footer-content" contenteditable="false">${this.escapeHtml(this.footerText)}</div>
        <div class="page-number-display">Página ${pageNum}</div>
      </div>
    `;

    return page;
  },

  /**
   * Vincula ouvintes de eventos da página
   */
  bindPageEvents(pageEl) {
    const bodyZone = pageEl.querySelector('.page-body-zone');
    const headerZone = pageEl.querySelector('.page-header-zone');
    const footerZone = pageEl.querySelector('.page-footer-zone');

    // Input no corpo da página dispara paginação e contador de palavras
    bodyZone.addEventListener('input', () => {
      this.triggerPaginationDebounce();
      if (window.handleEditorInput) window.handleEditorInput();
    });

    // Duplo clique no cabeçalho ou rodapé ativa o modo de edição
    headerZone.addEventListener('dblclick', (e) => {
      e.stopPropagation();
      this.enterHeaderFooterMode('header', pageEl);
    });

    footerZone.addEventListener('dblclick', (e) => {
      e.stopPropagation();
      this.enterHeaderFooterMode('footer', pageEl);
    });

    // Duplo clique no corpo desativa modo de cabeçalho
    bodyZone.addEventListener('dblclick', () => {
      if (this.isEditingHeaderFooter) {
        this.exitHeaderFooterMode();
      }
    });
  },

  /**
   * Ativa modo de edição de cabeçalho e rodapé (estilo Word 365)
   */
  enterHeaderFooterMode(targetZone = 'header', activePage = null) {
    this.isEditingHeaderFooter = true;
    document.body.classList.add('editing-hf');

    const pages = this.container.querySelectorAll('.word-page');
    pages.forEach(p => {
      const hContent = p.querySelector('.page-header-content');
      const fContent = p.querySelector('.page-footer-content');
      if (hContent) hContent.setAttribute('contenteditable', 'true');
      if (fContent) fContent.setAttribute('contenteditable', 'true');
    });

    // Mostra barra de ferramentas flutuante de Cabeçalho e Rodapé
    this.showHeaderFooterToolbar();

    // Foca na área solicitada
    const pageToFocus = activePage || pages[0];
    if (pageToFocus) {
      const elToFocus = targetZone === 'header' 
        ? pageToFocus.querySelector('.page-header-content')
        : pageToFocus.querySelector('.page-footer-content');
      if (elToFocus) {
        elToFocus.focus();
        // Seleciona o conteúdo para facilitar a edição
        const range = document.createRange();
        range.selectNodeContents(elToFocus);
        const sel = window.getSelection();
        sel.removeAllRanges();
        sel.addRange(range);
      }
    }
  },

  /**
   * Sai do modo de edição de cabeçalho e rodapé
   */
  exitHeaderFooterMode() {
    this.isEditingHeaderFooter = false;
    document.body.classList.remove('editing-hf');

    // Sincroniza o texto do cabeçalho da página ativa para todas as páginas
    const activeEl = document.activeElement;
    const activePage = (activeEl && activeEl.closest && activeEl.closest('.word-page'))
      || this.container.querySelector('.word-page.active-page')
      || this.container.querySelector('.word-page');
    const firstHeader = activePage ? activePage.querySelector('.page-header-content') : null;
    const firstFooter = activePage ? activePage.querySelector('.page-footer-content') : null;
    
    if (firstHeader) this.headerText = firstHeader.innerText.trim();
    if (firstFooter) this.footerText = firstFooter.innerText.trim();

    const pages = this.container.querySelectorAll('.word-page');
    pages.forEach(p => {
      const hContent = p.querySelector('.page-header-content');
      const fContent = p.querySelector('.page-footer-content');
      if (hContent) {
        hContent.setAttribute('contenteditable', 'false');
        hContent.textContent = this.headerText;
      }
      if (fContent) {
        fContent.setAttribute('contenteditable', 'false');
        fContent.textContent = this.footerText;
      }
    });

    // Oculta barra flutuante
    const tb = document.getElementById('hfFloatingToolbar');
    if (tb) tb.classList.add('hidden');

    this.updatePageNumbers();
  },

  /**
   * Barra de ferramentas flutuante de Cabeçalho e Rodapé
   */
  showHeaderFooterToolbar() {
    let tb = document.getElementById('hfFloatingToolbar');
    if (!tb) {
      tb = document.createElement('div');
      tb.id = 'hfFloatingToolbar';
      tb.className = 'hf-floating-toolbar';
      tb.innerHTML = `
        <div class="hf-tb-info">
          <i class="fa-solid fa-pen-nib"></i>
          <span>Modo de Edição de Cabeçalho e Rodapé</span>
        </div>
        <div class="hf-tb-actions">
          <button onclick="WordPaginator.insertHeaderDate()" class="btn-hf-item" title="Inserir data atual">📅 Inserir Data</button>
          <button onclick="WordPaginator.insertPageNumberPattern()" class="btn-hf-item" title="Inserir padrão Página X de Y">🔢 Número de Página</button>
          <button onclick="WordPaginator.exitHeaderFooterMode()" class="btn-hf-close">✕ Concluir (ESC)</button>
        </div>
      `;
      document.body.appendChild(tb);
    }
    tb.classList.remove('hidden');
  },

  insertHeaderDate() {
    const dateStr = new Date().toLocaleDateString('pt-BR');
    document.execCommand('insertText', false, dateStr);
  },

  insertPageNumberPattern() {
    const lang = (typeof currentLang !== 'undefined' ? currentLang : (localStorage.getItem('officeclone_lang') || localStorage.getItem('office_lang') || localStorage.getItem('4u_lang') || 'pt'));
    const text = lang === 'en' ? 'Page 1 of 1' : 'Página 1 de 1';
    document.execCommand('insertText', false, text);
  },

  /**
   * Dispara paginação com debounce para digitação fluida
   */
  triggerPaginationDebounce() {
    if (this.paginationDebounce) clearTimeout(this.paginationDebounce);
    this.paginationDebounce = setTimeout(() => {
      this.checkPagination();
    }, 250);
  },

  /**
   * Motor de Paginação A4 (Quebra de Página Automática)
   */
  checkPagination() {
    if (!this.container || this.isEditingHeaderFooter) return;

    const m = this.MARGIN_PRESETS[this.currentPreset];
    const topPx = Math.round(m.topCm * this.PIXELS_PER_CM);
    const bottomPx = Math.round(m.bottomCm * this.PIXELS_PER_CM);

    let pages = Array.from(this.container.querySelectorAll('.word-page'));
    let changed = false;

    for (let i = 0; i < pages.length; i++) {
      const page = pages[i];
      const pageH = page.classList.contains('page-landscape') ? (this.PAGE_WIDTH || 794) : this.PAGE_HEIGHT;
      const maxBodyHeight = pageH - topPx - bottomPx;
      const body = page.querySelector('.page-body-zone');
      if (!body) continue;

      // 1. VERIFICA TRANSBORDAMENTO (OVERFLOW): empurra nós que ultrapassaram a altura
      while (body.scrollHeight > maxBodyHeight && body.children.length > 1) {
        // Encontra ou cria a próxima página
        let nextPage = pages[i + 1];
        if (!nextPage) {
          nextPage = this.createPageElement(i + 2);
          this.container.appendChild(nextPage);
          this.bindPageEvents(nextPage);
          pages.push(nextPage);
        }

        const nextBody = nextPage.querySelector('.page-body-zone');
        // Move o último elemento da página atual para o início da próxima página
        const lastChild = body.lastElementChild;
        if (lastChild) {
          nextBody.prepend(lastChild);
          changed = true;
        } else {
          break;
        }
      }

      // 2. VERIFICA RETRAÇÃO (UNDERFLOW): se a página atual tem espaço de sobra e a próxima página tem conteúdo
      if (i < pages.length - 1) {
        const nextPage = pages[i + 1];
        const nextBody = nextPage.querySelector('.page-body-zone');
        
        while (nextBody && nextBody.firstElementChild) {
          const firstChild = nextBody.firstElementChild;
          // Testa mover para a página anterior
          body.appendChild(firstChild);
          if (body.scrollHeight > maxBodyHeight) {
            // Ultrapassou: devolve o elemento para a próxima página
            nextBody.prepend(firstChild);
            break;
          } else {
            changed = true;
          }
        }

        // Se a próxima página ficou completamente vazia, remove-a
        if (nextBody && nextBody.children.length === 0 && pages.length > 1) {
          nextPage.remove();
          pages.splice(i + 1, 1);
          changed = true;
          i--; // reavalia
        }
      }
    }

    this.updatePageNumbers();
    if (window.updateWordCount) window.updateWordCount();
  },

  /**
   * Insere Quebra de Página Manual (Ctrl+Enter ou botão do Ribbon)
   */
  insertPageBreak() {
    const sel = window.getSelection();
    if (!sel.rangeCount) return;

    const range = sel.getRangeAt(0);
    const activePage = range.startContainer.nodeType === Node.ELEMENT_NODE 
      ? range.startContainer.closest('.word-page')
      : range.startContainer.parentElement.closest('.word-page');

    if (!activePage) return;

    const currentPageNum = parseInt(activePage.dataset.pageNumber, 10);
    const newPage = this.createPageElement(currentPageNum + 1);
    const newBody = newPage.querySelector('.page-body-zone');

    // Se estiver no meio do texto, divide o conteúdo
    const bodyZone = activePage.querySelector('.page-body-zone');
    let moveNext = false;
    const toMove = [];

    Array.from(bodyZone.children).forEach(child => {
      if (child.contains(range.startContainer) || child === range.startContainer) {
        moveNext = true;
      } else if (moveNext) {
        toMove.push(child);
      }
    });

    toMove.forEach(c => newBody.appendChild(c));
    if (newBody.children.length === 0) {
      newBody.innerHTML = '<p><br></p>';
    }

    // Insere logo após a página ativa
    activePage.after(newPage);
    this.bindPageEvents(newPage);

    // Foca na nova página
    newBody.focus();
    this.updatePageNumbers();
  },

  /**
   * Atualiza a numeração de páginas ("Página X de Y") em cada rodapé e na barra de status
   */
  updatePageNumbers() {
    if (!this.container) {
      this.container = document.getElementById('pagesContainer');
    }
    if (!this.container) return;
    const pages = this.container.querySelectorAll('.word-page');
    const totalPages = pages.length;

    pages.forEach((page, idx) => {
      const pageNum = idx + 1;
      page.dataset.pageNumber = pageNum;
      page.classList.toggle('first-page-no-hf', pageNum === 1 && !!this.differentFirstPage);
      
      const numBadge = page.querySelector('.page-number-display');
      const isEn = (typeof currentLang !== 'undefined' ? currentLang : (localStorage.getItem('officeclone_lang') || localStorage.getItem('office_lang') || localStorage.getItem('4u_lang') || 'pt')) === 'en';
      if (numBadge) {
        numBadge.textContent = isEn ? `Page ${pageNum} of ${totalPages}` : `Página ${pageNum} de ${totalPages}`;
      }
    });

    // Atualiza o rodapé de status geral do app
    const isEn = (typeof currentLang !== 'undefined' ? currentLang : (localStorage.getItem('officeclone_lang') || localStorage.getItem('office_lang') || localStorage.getItem('4u_lang') || 'pt')) === 'en';
    const activePageEl = document.activeElement && document.activeElement.closest ? document.activeElement.closest('.word-page') : null;
    const allPagesArr = Array.from(pages);
    const activeIdx = activePageEl ? Math.max(1, allPagesArr.indexOf(activePageEl) + 1) : 1;
    const statusLabel = document.getElementById('pageCountLabel');
    if (statusLabel) {
      statusLabel.innerHTML = `<i class="fa-regular fa-file mr-1"></i> ${isEn ? `Page ${activeIdx} of ${totalPages || 1}` : `Página ${activeIdx} de ${totalPages || 1}`}`;
    }
  },

  /**
   * Aplica Preset de Margens (ABNT, Normal, Estreita)
   */
  applyMargins(presetKey = 'abnt', triggerCheck = true) {
    const preset = this.MARGIN_PRESETS[presetKey] || this.MARGIN_PRESETS.abnt;
    this.currentPreset = presetKey;

    const topPx = Math.round(preset.topCm * this.PIXELS_PER_CM);
    const leftPx = Math.round(preset.leftCm * this.PIXELS_PER_CM);
    const bottomPx = Math.round(preset.bottomCm * this.PIXELS_PER_CM);
    const rightPx = Math.round(preset.rightCm * this.PIXELS_PER_CM);

    document.documentElement.style.setProperty('--margin-top', `${topPx}px`);
    document.documentElement.style.setProperty('--margin-left', `${leftPx}px`);
    document.documentElement.style.setProperty('--margin-bottom', `${bottomPx}px`);
    document.documentElement.style.setProperty('--margin-right', `${rightPx}px`);

    // Atualiza régua visual
    this.renderRuler();

    // Notificação visual toast
    this.showToast(`📐 Margens definidas: ${preset.label}`);

    if (triggerCheck) {
      this.checkPagination();
    }
  },

  /**
   * Renderiza a Régua Métrica Interativa de 0 a 21 cm
   */
  renderRuler() {
    if (!this.rulerBar) return;

    const preset = this.MARGIN_PRESETS[this.currentPreset];
    const leftCm = preset.topCm ? preset.leftCm : 3.0;
    const rightCm = preset.rightCm ? preset.rightCm : 2.0;

    let marksHtml = '';
    // A4 possui 21 cm de largura
    for (let cm = 0; cm <= 21; cm++) {
      const isLeftMargin = cm < leftCm;
      const isRightMargin = cm > (21 - rightCm);
      const isMargin = isLeftMargin || isRightMargin;

      marksHtml += `
        <div class="ruler-cm-mark ${isMargin ? 'ruler-margin-zone' : ''}" style="width: ${this.PIXELS_PER_CM}px;">
          <span class="ruler-tick major"></span>
          <span class="ruler-num">${cm > 0 && cm < 21 ? cm : ''}</span>
          <span class="ruler-tick half"></span>
        </div>
      `;
    }

    this.rulerBar.innerHTML = `
      <div class="ruler-track" style="width: ${this.PAGE_WIDTH}px;">
        ${marksHtml}
        <!-- Marcador de Margem Esquerda -->
        <div class="ruler-pin left-pin" style="left: ${leftCm * this.PIXELS_PER_CM}px;" title="Margem Esquerda: ${leftCm} cm (${preset.name})">
          <div class="pin-head">▼</div>
        </div>
        <!-- Marcador de Margem Direita -->
        <div class="ruler-pin right-pin" style="left: ${(21 - rightCm) * this.PIXELS_PER_CM}px;" title="Margem Direita: ${rightCm} cm (${preset.name})">
          <div class="pin-head">▼</div>
        </div>
      </div>
    `;
  },

  /**
   * Obtém todo o conteúdo unificado de todas as páginas para salvamento e exportação
   */
  getFullHtmlContent() {
    const pages = this.container.querySelectorAll('.word-page');
    let fullHtml = '';
    pages.forEach(p => {
      const body = p.querySelector('.page-body-zone');
      if (body) fullHtml += body.innerHTML;
    });
    return fullHtml;
  },

  /**
   * Extrai os nós das páginas para exportação oficial no DocxExporter
   */
  getAllPageNodes() {
    const pages = this.container.querySelectorAll('.word-page');
    const result = [];
    pages.forEach((p, idx) => {
      const body = p.querySelector('.page-body-zone');
      if (body) {
        result.push({
          pageIndex: idx + 1,
          nodes: Array.from(body.childNodes)
        });
      }
    });
    return result;
  },

  escapeHtml(str) {
    if (!str) return '';
    return str.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  },

  showToast(msg) {
    if (window.DocxExporter && window.DocxExporter.showToast) {
      window.DocxExporter.showToast(msg);
    }
  }
};

window.WordPaginator = WordPaginator;
