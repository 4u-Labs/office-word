/**
 * WordClone - Módulo de Controles Tipográficos Profissionais
 * - Espaçamento entre Linhas (1.0, 1.15, 1.5 ABNT, 2.0)
 * - Alinhamento Avançado (Esquerda, Centro, Direita, Justificado Real)
 * - Pincel de Formatação (Format Painter com cópia/aplicação em 1 clique)
 * - Localizar e Substituir Interativo (Ctrl+H / Ctrl+F)
 */

const WordTypography = {
  // Estado do Pincel de Formatação
  isPainterActive: false,
  isPainterSticky: false,
  copiedStyles: null,

  // Estado do Localizar e Substituir
  searchMatches: [],
  currentMatchIndex: -1,
  lastSearchQuery: '',
  isCaseSensitive: false,
  isWholeWord: false,

  init() {
    this.createFindReplaceModal();
    this.bindEvents();
  },

  bindEvents() {
    // Atalhos de teclado
    document.addEventListener('keydown', (e) => {
      // Ctrl+H ou Cmd+H -> Localizar e Substituir
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'h') {
        e.preventDefault();
        this.openReplaceModal();
      }
      // Ctrl+F ou Cmd+F -> Localizar
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        this.openFindModal();
      }
      // ESC fecha Localizar/Substituir e cancela Pincel
      if (e.key === 'Escape') {
        if (this.isPainterActive) this.deactivateFormatPainter();
        this.closeFindModal();
      }
    });

    // Aplicação do Pincel de Formatação ao soltar seleção de texto
    document.addEventListener('mouseup', (e) => {
      if (!this.isPainterActive || !this.copiedStyles) return;

      // Verifica se o clique foi dentro da área de texto
      const bodyZone = e.target.closest('.page-body-zone');
      if (!bodyZone) return;

      setTimeout(() => {
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
          this.applyFormatPainterStyles();
          if (!this.isPainterSticky) {
            this.deactivateFormatPainter();
          }
        }
      }, 30);
    });

    // Atualiza estado visual dos botões de alinhamento na Ribbon conforme seleção
    document.addEventListener('selectionchange', () => {
      this.updateAlignmentRibbonState();
    });
  },

  /* ==========================================================================
     1. ESPAÇAMENTO ENTRE LINHAS (1.0, 1.15, 1.5 ABNT, 2.0)
     ========================================================================== */
  setLineSpacing(val) {
    const spacing = parseFloat(val) || 1.5;
    const blocks = this.getSelectedParagraphBlocks();

    if (blocks.length > 0) {
      blocks.forEach(block => {
        block.style.lineHeight = spacing.toString();
        // Ajuste fino de margem inferior para o ritmo vertical ABNT
        if (spacing === 1.5) {
          block.style.marginBottom = '12px';
        } else if (spacing === 2.0) {
          block.style.marginBottom = '16px';
        } else {
          block.style.marginBottom = '8px';
        }
      });
    } else {
      // Se não houver seleção, aplica em todo o corpo da página ativa
      const activeZone = document.querySelector('.page-body-zone');
      if (activeZone) {
        activeZone.style.lineHeight = spacing.toString();
      }
    }

    const labels = {
      '1.0': '1.0 (Simples)',
      '1.15': '1.15 (Padrão)',
      '1.5': '1.5 (Padrão ABNT Oficial)',
      '2.0': '2.0 (Duplo)'
    };

    this.showToast(`📐 Espaçamento entre linhas: ${labels[val] || val}`);
    if (window.handleEditorInput) window.handleEditorInput();
    if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
  },

  /* ==========================================================================
     2. ALINHAMENTO AVANÇADO & JUSTIFICADO REAL
     ========================================================================== */
  setAlignment(type) {
    const validAligns = ['left', 'center', 'right', 'justify'];
    if (!validAligns.includes(type)) type = 'left';

    const blocks = this.getSelectedParagraphBlocks();

    if (blocks.length > 0) {
      blocks.forEach(block => {
        block.style.textAlign = type;
        if (type === 'justify') {
          block.style.textJustify = 'inter-word';
          block.style.hyphens = 'auto';
        } else {
          block.style.textJustify = '';
        }
      });
    } else {
      // Fallback para document.execCommand
      const cmdMap = {
        left: 'justifyLeft',
        center: 'justifyCenter',
        right: 'justifyRight',
        justify: 'justifyFull'
      };
      document.execCommand(cmdMap[type], false, null);
    }

    this.updateAlignmentRibbonState(type);

    const labels = {
      left: 'Alinhado à Esquerda',
      center: 'Centralizado',
      right: 'Alinhado à Direita',
      justify: 'Justificado Real (ABNT)'
    };
    this.showToast(`✓ ${labels[type]}`);

    if (window.handleEditorInput) window.handleEditorInput();
    if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
  },

  updateAlignmentRibbonState(forcedType = null) {
    let currentAlign = forcedType;

    if (!currentAlign) {
      const activeEl = document.activeElement;
      const block = activeEl ? activeEl.closest('p, div, h1, h2, h3, h4, h5, h6, blockquote, li') : null;
      if (block) {
        currentAlign = block.style.textAlign || 'left';
      }
    }

    if (!currentAlign) return;

    ['left', 'center', 'right', 'justify'].forEach(t => {
      const btn = document.getElementById(`btnAlign_${t}`);
      if (btn) {
        if (t === currentAlign) {
          btn.classList.add('bg-blue-100', 'text-blue-700', 'dark:bg-blue-900/50', 'dark:text-blue-300');
        } else {
          btn.classList.remove('bg-blue-100', 'text-blue-700', 'dark:bg-blue-900/50', 'dark:text-blue-300');
        }
      }
    });
  },

  /* ==========================================================================
     3. PINCEL DE FORMATAÇÃO (FORMAT PAINTER)
     ========================================================================== */
  toggleFormatPainter(isDouble = false) {
    if (this.isPainterActive) {
      this.deactivateFormatPainter();
      return;
    }

    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) {
      alert('Selecione um texto antes de ativar o Pincel de Formatação.');
      return;
    }

    // Identifica o elemento sob o cursor
    let targetEl = sel.anchorNode;
    if (targetEl.nodeType === Node.TEXT_NODE) {
      targetEl = targetEl.parentElement;
    }

    if (!targetEl) return;

    const computed = window.getComputedStyle(targetEl);
    this.copiedStyles = {
      fontFamily: computed.fontFamily,
      fontSize: computed.fontSize,
      fontWeight: computed.fontWeight,
      fontStyle: computed.fontStyle,
      textDecoration: computed.textDecoration,
      color: computed.color,
      backgroundColor: computed.backgroundColor,
      lineHeight: computed.lineHeight,
      textAlign: computed.textAlign
    };

    this.isPainterActive = true;
    this.isPainterSticky = isDouble;
    document.body.classList.add('format-painter-active');

    const btn = document.getElementById('btnFormatPainter');
    if (btn) {
      btn.classList.add('active-painter');
    }

    this.showToast('🖌️ Pincel ativado! Selecione o texto de destino para aplicar o estilo.');
  },

  deactivateFormatPainter() {
    this.isPainterActive = false;
    this.isPainterSticky = false;
    this.copiedStyles = null;
    document.body.classList.remove('format-painter-active');

    const btn = document.getElementById('btnFormatPainter');
    if (btn) {
      btn.classList.remove('active-painter');
    }
  },

  applyFormatPainterStyles() {
    if (!this.copiedStyles) return;

    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;

    const s = this.copiedStyles;

    // Aplica via document.execCommand para manter histórico de desfazer (Ctrl+Z)
    document.execCommand('fontName', false, s.fontFamily);
    document.execCommand('foreColor', false, s.color);

    if (s.backgroundColor && s.backgroundColor !== 'rgba(0, 0, 0, 0)' && s.backgroundColor !== 'transparent') {
      document.execCommand('hiliteColor', false, s.backgroundColor);
    }

    const isBold = parseInt(s.fontWeight, 10) >= 600 || s.fontWeight === 'bold';
    if (isBold && !document.queryCommandState('bold')) {
      document.execCommand('bold', false, null);
    }

    const isItalic = s.fontStyle === 'italic';
    if (isItalic && !document.queryCommandState('italic')) {
      document.execCommand('italic', false, null);
    }

    // Aplica propriedades de bloco (line-height e text-align)
    const blocks = this.getSelectedParagraphBlocks();
    blocks.forEach(b => {
      if (s.lineHeight) b.style.lineHeight = s.lineHeight;
      if (s.textAlign) b.style.textAlign = s.textAlign;
    });

    this.showToast('✨ Estilo aplicado com sucesso!');
    if (window.handleEditorInput) window.handleEditorInput();
    if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
  },

  /* ==========================================================================
     4. LOCALIZAR E SUBSTITUIR INTERATIVO (CTRL+H / CTRL+F)
     ========================================================================== */
  createFindReplaceModal() {
    let modal = document.getElementById('findReplaceModal');
    if (modal) return;

    modal = document.createElement('div');
    modal.id = 'findReplaceModal';
    modal.className = 'find-replace-dialog hidden';
    modal.innerHTML = `
      <div class="fr-header">
        <div class="fr-tabs">
          <button type="button" id="frTabFind" class="fr-tab active" onclick="WordTypography.switchFrTab('find')">Localizar</button>
          <button type="button" id="frTabReplace" class="fr-tab" onclick="WordTypography.switchFrTab('replace')">Substituir</button>
        </div>
        <button type="button" class="fr-close-btn" onclick="WordTypography.closeFindModal()" title="Fechar (ESC)">✕</button>
      </div>

      <div class="fr-body">
        <!-- Campo Localizar -->
        <div class="fr-field">
          <label for="frFindInput" class="fr-label">Localizar:</label>
          <div class="fr-input-wrap">
            <input type="text" id="frFindInput" placeholder="Digite o termo de busca..." autocomplete="off">
            <span id="frMatchesBadge" class="fr-badge">0 / 0</span>
          </div>
        </div>

        <!-- Campo Substituir -->
        <div class="fr-field" id="frReplaceField">
          <label for="frReplaceInput" class="fr-label">Substituir por:</label>
          <div class="fr-input-wrap">
            <input type="text" id="frReplaceInput" placeholder="Novo texto substituto..." autocomplete="off">
          </div>
        </div>

        <!-- Opções Avançadas -->
        <div class="fr-options">
          <label class="fr-checkbox-label">
            <input type="checkbox" id="frCaseCheck" onchange="WordTypography.onOptionChange()">
            <span>Diferenciar maiúsculas/minúsculas</span>
          </label>
          <label class="fr-checkbox-label">
            <input type="checkbox" id="frWholeWordCheck" onchange="WordTypography.onOptionChange()">
            <span>Palavra inteira</span>
          </label>
        </div>
      </div>

      <div class="fr-footer">
        <div class="flex items-center gap-1.5">
          <button type="button" class="btn-fr-nav" onclick="WordTypography.navigateMatch(-1)" title="Ocorrência Anterior (Shift+F3)"><i class="fa-solid fa-chevron-up"></i></button>
          <button type="button" class="btn-fr-nav" onclick="WordTypography.navigateMatch(1)" title="Próxima Ocorrência (F3)"><i class="fa-solid fa-chevron-down"></i></button>
        </div>

        <div class="flex items-center gap-2">
          <button type="button" id="btnFrReplace" class="btn-fr-action" onclick="WordTypography.executeReplace()">Substituir</button>
          <button type="button" id="btnFrReplaceAll" class="btn-fr-action btn-fr-primary" onclick="WordTypography.executeReplaceAll()">Substituir Tudo</button>
        </div>
      </div>
    `;

    document.body.appendChild(modal);

    // Eventos do input de busca com debounce
    let searchDebounce = null;
    const findInput = modal.querySelector('#frFindInput');
    findInput.addEventListener('input', () => {
      if (searchDebounce) clearTimeout(searchDebounce);
      searchDebounce = setTimeout(() => {
        this.performSearch(findInput.value);
      }, 150);
    });

    findInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        this.navigateMatch(e.shiftKey ? -1 : 1);
      }
    });

    // Torna a janela flutuante arrastável (draggable)
    this.makeDraggable(modal, modal.querySelector('.fr-header'));
  },

  openFindModal() {
    this.createFindReplaceModal();
    const modal = document.getElementById('findReplaceModal');
    modal.classList.remove('hidden');
    this.switchFrTab('find');
    const input = document.getElementById('frFindInput');
    input.focus();
    input.select();
  },

  openReplaceModal() {
    this.createFindReplaceModal();
    const modal = document.getElementById('findReplaceModal');
    modal.classList.remove('hidden');
    this.switchFrTab('replace');
    const replaceInput = document.getElementById('frReplaceInput');
    const findInput = document.getElementById('frFindInput');
    if (!findInput.value) {
      findInput.focus();
    } else {
      replaceInput.focus();
      replaceInput.select();
    }
  },

  closeFindModal() {
    const modal = document.getElementById('findReplaceModal');
    if (modal) modal.classList.add('hidden');
    this.clearHighlights();
  },

  switchFrTab(tabName) {
    const tabFind = document.getElementById('frTabFind');
    const tabReplace = document.getElementById('frTabReplace');
    const replaceField = document.getElementById('frReplaceField');
    const btnReplace = document.getElementById('btnFrReplace');
    const btnReplaceAll = document.getElementById('btnFrReplaceAll');

    if (tabName === 'find') {
      tabFind.classList.add('active');
      tabReplace.classList.remove('active');
      replaceField.classList.add('hidden');
      btnReplace.classList.add('hidden');
      btnReplaceAll.classList.add('hidden');
    } else {
      tabReplace.classList.add('active');
      tabFind.classList.remove('active');
      replaceField.classList.remove('hidden');
      btnReplace.classList.remove('hidden');
      btnReplaceAll.classList.remove('hidden');
    }
  },

  onOptionChange() {
    this.isCaseSensitive = document.getElementById('frCaseCheck')?.checked || false;
    this.isWholeWord = document.getElementById('frWholeWordCheck')?.checked || false;
    const query = document.getElementById('frFindInput')?.value || '';
    this.performSearch(query);
  },

  /**
   * Realiza a varredura e destaca as ocorrências encontradas
   */
  performSearch(query) {
    this.clearHighlights();
    this.lastSearchQuery = query;
    const badge = document.getElementById('frMatchesBadge');

    if (!query || query.trim() === '') {
      if (badge) badge.textContent = '0 / 0';
      this.searchMatches = [];
      this.currentMatchIndex = -1;
      return;
    }

    const pages = document.querySelectorAll('.page-body-zone');
    let regexFlags = 'g';
    if (!this.isCaseSensitive) regexFlags += 'i';

    let escaped = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    if (this.isWholeWord) escaped = `\\b${escaped}\\b`;

    const regex = new RegExp(escaped, regexFlags);

    // Substitui nós de texto por nós com destaque <mark class="find-highlight">
    pages.forEach(bodyZone => {
      this.highlightTextInNode(bodyZone, regex);
    });

    this.searchMatches = Array.from(document.querySelectorAll('.find-highlight'));
    const total = this.searchMatches.length;

    if (total > 0) {
      this.currentMatchIndex = 0;
      this.updateActiveMatchHighlight();
      if (badge) badge.textContent = `1 de ${total}`;
    } else {
      this.currentMatchIndex = -1;
      if (badge) badge.textContent = 'Nenhuma';
    }
  },

  highlightTextInNode(rootNode, regex) {
    const walker = document.createTreeWalker(
      rootNode,
      NodeFilter.SHOW_TEXT,
      {
        acceptNode(node) {
          if (node.parentElement && node.parentElement.closest('.find-highlight')) return NodeFilter.FILTER_REJECT;
          if (!node.textContent.trim()) return NodeFilter.FILTER_REJECT;
          return NodeFilter.FILTER_ACCEPT;
        }
      }
    );

    const textNodes = [];
    while (walker.nextNode()) {
      textNodes.push(walker.currentNode);
    }

    textNodes.forEach(node => {
      const text = node.textContent;
      if (regex.test(text)) {
        const frag = document.createDocumentFragment();
        let lastIndex = 0;
        text.replace(regex, (match, offset) => {
          if (offset > lastIndex) {
            frag.appendChild(document.createTextNode(text.substring(lastIndex, offset)));
          }
          const mark = document.createElement('mark');
          mark.className = 'find-highlight';
          mark.textContent = match;
          frag.appendChild(mark);
          lastIndex = offset + match.length;
        });
        if (lastIndex < text.length) {
          frag.appendChild(document.createTextNode(text.substring(lastIndex)));
        }
        node.parentNode.replaceChild(frag, node);
      }
    });
  },

  clearHighlights() {
    const marks = document.querySelectorAll('.find-highlight');
    marks.forEach(mark => {
      const parent = mark.parentNode;
      if (parent) {
        parent.replaceChild(document.createTextNode(mark.textContent), mark);
        parent.normalize();
      }
    });
    this.searchMatches = [];
    this.currentMatchIndex = -1;
  },

  navigateMatch(delta) {
    if (this.searchMatches.length === 0) return;

    this.currentMatchIndex = (this.currentMatchIndex + delta + this.searchMatches.length) % this.searchMatches.length;
    this.updateActiveMatchHighlight();

    const badge = document.getElementById('frMatchesBadge');
    if (badge) {
      badge.textContent = `${this.currentMatchIndex + 1} de ${this.searchMatches.length}`;
    }
  },

  updateActiveMatchHighlight() {
    this.searchMatches.forEach(m => m.classList.remove('current'));
    const current = this.searchMatches[this.currentMatchIndex];
    if (current) {
      current.classList.add('current');
      current.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  },

  /**
   * Substitui a ocorrência atual pelo termo do campo Substituir
   */
  executeReplace() {
    if (this.currentMatchIndex < 0 || this.searchMatches.length === 0) return;

    const currentMark = this.searchMatches[this.currentMatchIndex];
    const replaceWith = document.getElementById('frReplaceInput')?.value || '';

    if (currentMark) {
      const textNode = document.createTextNode(replaceWith);
      currentMark.parentNode.replaceChild(textNode, currentMark);
      this.showToast('✓ Substituição realizada');

      if (window.handleEditorInput) window.handleEditorInput();
      if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();

      // Atualiza lista de correspondências
      const query = document.getElementById('frFindInput')?.value || '';
      this.performSearch(query);
    }
  },

  /**
   * Substitui todas as ocorrências de uma só vez
   */
  executeReplaceAll() {
    const query = document.getElementById('frFindInput')?.value || '';
    const replaceWith = document.getElementById('frReplaceInput')?.value || '';

    if (!query) return;

    const total = this.searchMatches.length;
    if (total === 0) {
      alert('Nenhuma ocorrência encontrada para substituir.');
      return;
    }

    this.searchMatches.forEach(mark => {
      const textNode = document.createTextNode(replaceWith);
      mark.parentNode.replaceChild(textNode, mark);
    });

    this.clearHighlights();
    this.showToast(`🎉 ${total} ocorrências substituídas com sucesso!`);

    const badge = document.getElementById('frMatchesBadge');
    if (badge) badge.textContent = `0 / 0`;

    if (window.handleEditorInput) window.handleEditorInput();
    if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
  },

  /* ==========================================================================
     UTILITÁRIOS
     ========================================================================== */
  getSelectedParagraphBlocks() {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return [];

    const range = sel.getRangeAt(0);
    const container = range.commonAncestorContainer;

    const root = container.nodeType === Node.ELEMENT_NODE ? container : container.parentElement;
    const bodyZone = root.closest('.page-body-zone');
    if (!bodyZone) return [];

    // Se estiver dentro de um bloco único
    const singleBlock = root.closest('p, div, h1, h2, h3, h4, h5, h6, blockquote, li');
    if (singleBlock && sel.isCollapsed) {
      return [singleBlock];
    }

    // Se abranger múltiplos blocos
    const blocks = [];
    const candidates = bodyZone.querySelectorAll('p, div, h1, h2, h3, h4, h5, h6, blockquote, li');
    candidates.forEach(node => {
      if (range.intersectsNode(node)) {
        blocks.push(node);
      }
    });

    return blocks.length ? blocks : (singleBlock ? [singleBlock] : []);
  },

  makeDraggable(element, handle) {
    let pos1 = 0, pos2 = 0, pos3 = 0, pos4 = 0;
    handle.style.cursor = 'move';
    handle.onmousedown = (e) => {
      e.preventDefault();
      pos3 = e.clientX;
      pos4 = e.clientY;
      document.onmouseup = () => {
        document.onmouseup = null;
        document.onmousemove = null;
      };
      document.onmousemove = (moveEvt) => {
        moveEvt.preventDefault();
        pos1 = pos3 - moveEvt.clientX;
        pos2 = pos4 - moveEvt.clientY;
        pos3 = moveEvt.clientX;
        pos4 = moveEvt.clientY;
        element.style.top = `${Math.max(10, element.offsetTop - pos2)}px`;
        element.style.left = `${Math.max(10, element.offsetLeft - pos1)}px`;
      };
    };
  },

  showToast(msg) {
    if (window.DocxExporter && window.DocxExporter.showToast) {
      window.DocxExporter.showToast(msg);
    }
  }
};

window.WordTypography = WordTypography;
