/**
 * WordClone - Módulo de Gestão Avançada de Imagens
 * Drag & Drop, Alças de Redimensionamento Interativas e Modos de Quebra de Texto (Inline, Ajustado, Atrás do Texto)
 */

const WordImageManager = {
  activeWrapper: null,
  activeImg: null,
  isResizing: false,
  resizeData: null,

  init() {
    this.createLayoutPopover();
    this.bindGlobalEvents();
    this.wrapExistingImages();
  },

  /**
   * Envolve quaisquer imagens existentes no documento no contêiner interativo
   */
  wrapExistingImages() {
    const images = document.querySelectorAll('.page-body-zone img:not(.wrapped-img)');
    images.forEach(img => this.wrapImage(img));
  },

  /**
   * Vincula eventos globais de drag & drop, paste, seleção e atalhos
   */
  bindGlobalEvents() {
    const container = document.getElementById('pagesContainer') || document.body;

    // 1. DRAG AND DROP DE ARQUIVOS
    window.addEventListener('dragover', (e) => {
      if (this.hasImageFiles(e)) {
        e.preventDefault();
        e.dataTransfer.dropEffect = 'copy';
        const page = e.target.closest('.word-page');
        if (page) {
          page.classList.add('drag-over-page');
        }
      }
    });

    window.addEventListener('dragleave', (e) => {
      const page = e.target.closest('.word-page');
      if (page && !page.contains(e.relatedTarget)) {
        page.classList.remove('drag-over-page');
      }
    });

    window.addEventListener('drop', (e) => {
      document.querySelectorAll('.drag-over-page').forEach(p => p.classList.remove('drag-over-page'));
      if (this.hasImageFiles(e)) {
        e.preventDefault();
        e.stopPropagation();

        const files = Array.from(e.dataTransfer.files).filter(f => f.type.startsWith('image/'));
        if (files.length > 0) {
          // Determina a zona de corpo da página onde ocorreu o drop
          const page = e.target.closest('.word-page');
          const bodyZone = page ? page.querySelector('.page-body-zone') : document.querySelector('.page-body-zone');
          files.forEach(file => this.insertImageFile(file, bodyZone));
        }
      }
    });

    // 2. PASTE DE IMAGEM DA ÁREA DE TRANSFERÊNCIA (Ctrl+V)
    document.addEventListener('paste', (e) => {
      if (e.clipboardData && e.clipboardData.items) {
        const items = Array.from(e.clipboardData.items);
        const imageItem = items.find(item => item.type.startsWith('image/'));
        if (imageItem) {
          e.preventDefault();
          const file = imageItem.getAsFile();
          if (file) {
            const activeZone = document.activeElement && document.activeElement.classList.contains('page-body-zone')
              ? document.activeElement
              : document.querySelector('.page-body-zone');
            this.insertImageFile(file, activeZone);
          }
        }
      }
    });

    // 3. SELEÇÃO DE IMAGEM AO CLICAR
    document.addEventListener('click', (e) => {
      const img = e.target.closest('.word-image-wrapper img');
      if (img) {
        e.stopPropagation();
        const wrapper = img.closest('.word-image-wrapper');
        this.selectImage(wrapper, img);
        return;
      }

      // Clicou fora de qualquer imagem e do popover de layout
      const popover = document.getElementById('imgLayoutPopover');
      if (!e.target.closest('.word-image-wrapper') && (!popover || !popover.contains(e.target))) {
        this.deselectImage();
      }
    });

    // 4. ATALHOS DE TECLADO (Delete/Backspace para excluir imagem selecionada, ESC para desmarcar)
    document.addEventListener('keydown', (e) => {
      if (this.activeWrapper) {
        if (e.key === 'Delete' || e.key === 'Backspace') {
          // Se o usuário não estiver editando texto dentro de outro elemento
          if (document.activeElement === document.body || document.activeElement === this.activeWrapper) {
            e.preventDefault();
            this.deleteActiveImage();
          }
        } else if (e.key === 'Escape') {
          this.deselectImage();
        }
      }
    });

    // 5. OBSERVA ADIÇÕES DINÂMICAS DE IMAGENS NO DOM
    const observer = new MutationObserver(() => {
      this.wrapExistingImages();
    });
    observer.observe(document.body, { childList: true, subtree: true });
  },

  hasImageFiles(e) {
    if (!e.dataTransfer || !e.dataTransfer.types) return false;
    return Array.from(e.dataTransfer.types).includes('Files');
  },

  /**
   * Lê um arquivo de imagem e insere no documento
   */
  insertImageFile(file, targetBodyZone = null) {
    if (!file || !file.type.startsWith('image/')) return;

    const reader = new FileReader();
    reader.onload = (loadEvent) => {
      const dataUri = loadEvent.target.result;
      this.insertImageDataUri(dataUri, targetBodyZone);
    };
    reader.readAsDataURL(file);
  },

  /**
   * Cria o elemento de imagem envolto e insere no cursor ou na zona indicada
   */
  insertImageDataUri(dataUri, targetZone = null) {
    const wrapper = document.createElement('div');
    wrapper.className = 'word-image-wrapper wrap-inline';
    wrapper.setAttribute('contenteditable', 'false');

    const img = document.createElement('img');
    img.src = dataUri;
    img.className = 'wrapped-img';
    img.style.maxWidth = '100%';
    img.style.maxHeight = '480px';
    img.style.display = 'block';
    img.style.borderRadius = '3px';

    wrapper.appendChild(img);
    this.attachHandlesAndControls(wrapper, img);

    // Insere no documento
    const zone = targetZone || document.querySelector('.page-body-zone');
    if (zone) {
      // Tenta inserir na seleção atual se estiver dentro do editor
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && zone.contains(sel.anchorNode)) {
        const range = sel.getRangeAt(0);
        range.insertNode(wrapper);
        range.collapse(false);
      } else {
        zone.appendChild(wrapper);
      }
    }

    // Seleciona a nova imagem automaticamente
    setTimeout(() => {
      this.selectImage(wrapper, img);
      if (window.handleEditorInput) window.handleEditorInput();
      if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
      this.showToast('🖼️ Imagem inserida com sucesso! Use as alças para redimensionar.');
    }, 50);
  },

  /**
   * Envolve uma imagem já existente que ainda não possua o wrapper
   */
  wrapImage(img) {
    if (img.classList.contains('wrapped-img') || img.closest('.word-image-wrapper')) return;

    const wrapper = document.createElement('div');
    wrapper.className = 'word-image-wrapper wrap-inline';
    wrapper.setAttribute('contenteditable', 'false');

    img.classList.add('wrapped-img');
    img.parentNode.insertBefore(wrapper, img);
    wrapper.appendChild(img);

    this.attachHandlesAndControls(wrapper, img);
  },

  /**
   * Adiciona as 8 alças de redimensionamento e botão de layout
   */
  attachHandlesAndControls(wrapper, img) {
    // Evita duplicidade de alças
    if (wrapper.querySelector('.resize-handle')) return;

    const handles = ['nw', 'ne', 'sw', 'se', 'n', 's', 'e', 'w'];
    handles.forEach(h => {
      const handleEl = document.createElement('div');
      handleEl.className = `resize-handle handle-${h}`;
      handleEl.dataset.handle = h;
      handleEl.addEventListener('pointerdown', (e) => this.startResize(e, h, wrapper, img));
      wrapper.appendChild(handleEl);
    });

    // Botão de Opções de Quebra de Texto (Layout Options clássico do Word)
    const layoutBtn = document.createElement('button');
    layoutBtn.type = 'button';
    layoutBtn.className = 'img-layout-btn';
    layoutBtn.title = 'Opções de Quebra de Texto';
    layoutBtn.innerHTML = '<i class="fa-solid fa-shapes"></i>';
    layoutBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      this.toggleLayoutPopover(wrapper);
    });
    wrapper.appendChild(layoutBtn);
  },

  /**
   * Seleciona a imagem ativa e exibe moldura com alças
   */
  selectImage(wrapper, img) {
    this.deselectImage();
    this.activeWrapper = wrapper;
    this.activeImg = img;
    wrapper.classList.add('is-selected');
    wrapper.focus();
  },

  /**
   * Desmarca a imagem ativa e oculta alças visuais
   */
  deselectImage() {
    if (this.activeWrapper) {
      this.activeWrapper.classList.remove('is-selected');
      this.activeWrapper = null;
      this.activeImg = null;
    }
    const popover = document.getElementById('imgLayoutPopover');
    if (popover) popover.classList.add('hidden');
  },

  /**
   * Inicia o Redimensionamento com Arrastar
   */
  startResize(e, handleType, wrapper, img) {
    e.preventDefault();
    e.stopPropagation();

    this.isResizing = true;
    const startX = e.clientX;
    const startY = e.clientY;
    const startWidth = img.offsetWidth || img.getBoundingClientRect().width;
    const startHeight = img.offsetHeight || img.getBoundingClientRect().height;
    const aspectRatio = startWidth / (startHeight || 1);

    const onPointerMove = (moveEvent) => {
      if (!this.isResizing) return;
      const dx = moveEvent.clientX - startX;
      const dy = moveEvent.clientY - startY;

      let newWidth = startWidth;
      let newHeight = startHeight;

      if (handleType === 'se') {
        newWidth = startWidth + dx;
        newHeight = newWidth / aspectRatio;
      } else if (handleType === 'sw') {
        newWidth = startWidth - dx;
        newHeight = newWidth / aspectRatio;
      } else if (handleType === 'ne') {
        newWidth = startWidth + dx;
        newHeight = newWidth / aspectRatio;
      } else if (handleType === 'nw') {
        newWidth = startWidth - dx;
        newHeight = newWidth / aspectRatio;
      } else if (handleType === 'e') {
        newWidth = startWidth + dx;
      } else if (handleType === 'w') {
        newWidth = startWidth - dx;
      } else if (handleType === 's') {
        newHeight = startHeight + dy;
      } else if (handleType === 'n') {
        newHeight = startHeight - dy;
      }

      // Limites mínimos e máximos da folha
      newWidth = Math.max(50, Math.min(720, Math.round(newWidth)));
      newHeight = Math.max(40, Math.min(1000, Math.round(newHeight)));

      img.style.width = `${newWidth}px`;
      if (['se', 'sw', 'ne', 'nw'].includes(handleType)) {
        img.style.height = 'auto'; // Mantém proporção nítida
      } else {
        img.style.height = `${newHeight}px`;
      }
    };

    const onPointerUp = () => {
      this.isResizing = false;
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);

      if (window.handleEditorInput) window.handleEditorInput();
      if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
  },

  /**
   * Cria o Popover de Opções de Layout (Quebra de Texto estilo Word)
   */
  createLayoutPopover() {
    let popover = document.getElementById('imgLayoutPopover');
    if (popover) return;

    popover = document.createElement('div');
    popover.id = 'imgLayoutPopover';
    popover.className = 'img-layout-popover hidden';
    popover.innerHTML = `
      <div class="popover-title">
        <i class="fa-solid fa-shapes text-blue-600 mr-1.5"></i> Opções de Quebra de Texto
      </div>

      <div class="wrap-modes-grid">
        <!-- 1. Em Linha com o Texto -->
        <button type="button" class="wrap-mode-btn" onclick="WordImageManager.setTextWrap('wrap-inline')" title="Em Linha com o Texto (comporta-se como texto normal)">
          <div class="wrap-icon"><i class="fa-solid fa-bars-staggered text-blue-600"></i></div>
          <span>Em Linha</span>
        </button>

        <!-- 2. Ajustado ao Texto (Float Esquerda) -->
        <button type="button" class="wrap-mode-btn" onclick="WordImageManager.setTextWrap('wrap-square')" title="Ajustado (o texto contorna a imagem)">
          <div class="wrap-icon"><i class="fa-solid fa-square text-emerald-600"></i></div>
          <span>Ajustado</span>
        </button>

        <!-- 3. Ajustado à Direita -->
        <button type="button" class="wrap-mode-btn" onclick="WordImageManager.setTextWrap('wrap-square-right')" title="Ajustado à Direita">
          <div class="wrap-icon"><i class="fa-solid fa-align-right text-teal-600"></i></div>
          <span>Ajust. Dir.</span>
        </button>

        <!-- 4. Atrás do Texto -->
        <button type="button" class="wrap-mode-btn" onclick="WordImageManager.setTextWrap('wrap-behind')" title="Atrás do Texto (marca d'água / fundo)">
          <div class="wrap-icon"><i class="fa-regular fa-clone text-amber-600"></i></div>
          <span>Atrás</span>
        </button>

        <!-- 5. Em Frente ao Texto -->
        <button type="button" class="wrap-mode-btn" onclick="WordImageManager.setTextWrap('wrap-front')" title="Em Frente ao Texto">
          <div class="wrap-icon"><i class="fa-solid fa-clone text-purple-600"></i></div>
          <span>Em Frente</span>
        </button>
      </div>

      <div class="popover-actions">
        <div class="flex items-center gap-1.5 justify-between">
          <button type="button" class="btn-align-quick" onclick="WordImageManager.setImageAlign('left')" title="Alinhar à Esquerda"><i class="fa-solid fa-align-left"></i></button>
          <button type="button" class="btn-align-quick" onclick="WordImageManager.setImageAlign('center')" title="Centralizar"><i class="fa-solid fa-align-center"></i></button>
          <button type="button" class="btn-align-quick" onclick="WordImageManager.setImageAlign('right')" title="Alinhar à Direita"><i class="fa-solid fa-align-right"></i></button>
          <button type="button" class="btn-del-img" onclick="WordImageManager.deleteActiveImage()" title="Excluir Imagem"><i class="fa-solid fa-trash-can text-red-500"></i></button>
        </div>
      </div>
    `;

    document.body.appendChild(popover);
  },

  /**
   * Abre/Fecha o Popover de Opções de Layout
   */
  toggleLayoutPopover(wrapper) {
    const popover = document.getElementById('imgLayoutPopover');
    if (!popover) return;

    if (!popover.classList.contains('hidden')) {
      popover.classList.add('hidden');
      return;
    }

    const rect = wrapper.getBoundingClientRect();
    popover.style.top = `${Math.max(10, rect.top + window.scrollY - 10)}px`;
    popover.style.left = `${Math.min(window.innerWidth - 230, rect.right + window.scrollX + 8)}px`;
    popover.classList.remove('hidden');
  },

  /**
   * Aplica o modo de quebra de texto
   */
  setTextWrap(modeClass) {
    if (!this.activeWrapper) return;

    // Remove classes anteriores
    this.activeWrapper.classList.remove('wrap-inline', 'wrap-square', 'wrap-square-right', 'wrap-behind', 'wrap-front');
    this.activeWrapper.classList.add(modeClass);

    const labels = {
      'wrap-inline': 'Em Linha com o Texto',
      'wrap-square': 'Ajustado (Contorno de Texto)',
      'wrap-square-right': 'Ajustado à Direita',
      'wrap-behind': 'Atrás do Texto',
      'wrap-front': 'Em Frente ao Texto'
    };

    const popover = document.getElementById('imgLayoutPopover');
    if (popover) popover.classList.add('hidden');

    this.showToast(`📐 Quebra de texto: ${labels[modeClass] || modeClass}`);
    if (window.handleEditorInput) window.handleEditorInput();
    if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
  },

  /**
   * Alinha a imagem
   */
  setImageAlign(align) {
    if (!this.activeWrapper) return;
    if (align === 'center') {
      this.activeWrapper.style.margin = '12px auto';
      this.activeWrapper.style.display = 'table';
    } else if (align === 'right') {
      this.activeWrapper.style.margin = '12px 0 12px auto';
      this.activeWrapper.style.display = 'table';
    } else {
      this.activeWrapper.style.margin = '12px auto 12px 0';
      this.activeWrapper.style.display = 'table';
    }

    if (window.handleEditorInput) window.handleEditorInput();
    if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
  },

  /**
   * Exclui a imagem selecionada
   */
  deleteActiveImage() {
    if (!this.activeWrapper) return;
    this.activeWrapper.remove();
    this.deselectImage();
    this.showToast('🗑️ Imagem removida');
    if (window.handleEditorInput) window.handleEditorInput();
    if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
  },

  showToast(msg) {
    if (window.DocxExporter && window.DocxExporter.showToast) {
      window.DocxExporter.showToast(msg);
    }
  }
};

window.WordImageManager = WordImageManager;
