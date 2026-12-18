/**
 * WordClone - Módulo de Gestão Avançada de Tabelas e Menus de Contexto
 * Inserção dinâmica via grade seletora e menu de contexto profissional estilo Word 365
 */

const WordTableManager = {
  activeCell: null,
  activeTable: null,
  selectedCells: new Set(),
  isSelectingCells: false,

  init() {
    this.createInsertDropdown();
    this.createContextMenu();
    this.bindEvents();
  },

  /**
   * Vincula eventos de clique, seleção e menu de contexto
   */
  bindEvents() {
    // Menu de contexto com botão direito em tabelas
    document.addEventListener('contextmenu', (e) => {
      const cell = e.target.closest('td, th');
      if (cell && cell.closest('.page-body-zone')) {
        e.preventDefault();
        this.openContextMenu(e, cell);
      } else {
        this.closeContextMenu();
      }
    });

    // Fechar menus ao clicar fora
    document.addEventListener('click', (e) => {
      const ctxMenu = document.getElementById('tableContextMenu');
      if (ctxMenu && !ctxMenu.contains(e.target)) {
        this.closeContextMenu();
      }

      const insertDropdown = document.getElementById('tableInsertDropdown');
      const tableBtn = document.getElementById('btnInsertTableRibbon');
      if (insertDropdown && !insertDropdown.contains(e.target) && (!tableBtn || !tableBtn.contains(e.target))) {
        insertDropdown.classList.add('hidden');
      }
    });

    // Fechar menus com tecla ESC
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        this.closeContextMenu();
        const insertDropdown = document.getElementById('tableInsertDropdown');
        if (insertDropdown) insertDropdown.classList.add('hidden');
        this.clearCellSelection();
      }
    });

    // Seleção de múltiplas células com clique e arrasto
    document.addEventListener('mousedown', (e) => {
      const cell = e.target.closest('td, th');
      if (cell && cell.closest('.page-body-zone')) {
        if (!e.ctrlKey && !e.shiftKey) {
          this.clearCellSelection();
        }
        this.isSelectingCells = true;
        this.selectCell(cell);
      } else if (!e.target.closest('#tableContextMenu')) {
        this.clearCellSelection();
      }
    });

    document.addEventListener('mouseover', (e) => {
      if (this.isSelectingCells) {
        const cell = e.target.closest('td, th');
        if (cell && cell.closest('.page-body-zone')) {
          this.selectCell(cell);
        }
      }
    });

    document.addEventListener('mouseup', () => {
      this.isSelectingCells = false;
    });
  },

  /**
   * Cria o dropdown com a grade interativa de inserção de tabelas (até 10x8)
   */
  createInsertDropdown() {
    let dropdown = document.getElementById('tableInsertDropdown');
    if (dropdown) return;

    dropdown = document.createElement('div');
    dropdown.id = 'tableInsertDropdown';
    dropdown.className = 'table-insert-dropdown hidden';

    let gridHtml = '<div class="table-grid-matrix" id="tableGridMatrix">';
    for (let r = 0; r < 8; r++) {
      for (let c = 0; c < 10; c++) {
        gridHtml += `<div class="grid-cell-box" data-row="${r + 1}" data-col="${c + 1}"></div>`;
      }
    }
    gridHtml += '</div>';

    dropdown.innerHTML = `
      <div class="dropdown-header">
        <span class="grid-size-label" id="gridSizeLabel">Inserir Tabela</span>
      </div>
      ${gridHtml}
      <div class="dropdown-footer">
        <button type="button" class="btn-custom-table" onclick="WordTableManager.promptCustomTable()">
          <i class="fa-solid fa-table-cells mr-1.5"></i> Tabela Personalizada...
        </button>
      </div>
    `;

    document.body.appendChild(dropdown);

    // Eventos de hover e clique na grade
    const matrix = dropdown.querySelector('#tableGridMatrix');
    const label = dropdown.querySelector('#gridSizeLabel');

    matrix.addEventListener('mousemove', (e) => {
      const target = e.target.closest('.grid-cell-box');
      if (!target) return;

      const r = parseInt(target.dataset.row, 10);
      const c = parseInt(target.dataset.col, 10);
      label.textContent = `${c} x ${r} Tabela`;

      const allCells = matrix.querySelectorAll('.grid-cell-box');
      allCells.forEach(cell => {
        const cr = parseInt(cell.dataset.row, 10);
        const cc = parseInt(cell.dataset.col, 10);
        if (cr <= r && cc <= c) {
          cell.classList.add('highlighted');
        } else {
          cell.classList.remove('highlighted');
        }
      });
    });

    matrix.addEventListener('mouseleave', () => {
      label.textContent = 'Inserir Tabela';
      matrix.querySelectorAll('.grid-cell-box').forEach(c => c.classList.remove('highlighted'));
    });

    matrix.addEventListener('click', (e) => {
      const target = e.target.closest('.grid-cell-box');
      if (!target) return;

      const r = parseInt(target.dataset.row, 10);
      const c = parseInt(target.dataset.col, 10);
      this.insertTable(r, c);
      dropdown.classList.add('hidden');
    });
  },

  /**
   * Alterna a exibição do menu de grade ao clicar no botão da Ribbon
   */
  toggleInsertDropdown(anchorBtn) {
    const dropdown = document.getElementById('tableInsertDropdown');
    if (!dropdown) return;

    if (!dropdown.classList.contains('hidden')) {
      dropdown.classList.add('hidden');
      return;
    }

    const rect = anchorBtn.getBoundingClientRect();
    dropdown.style.top = `${rect.bottom + window.scrollY + 4}px`;
    dropdown.style.left = `${Math.max(10, rect.left + window.scrollX - 60)}px`;
    dropdown.classList.remove('hidden');
  },

  /**
   * Insere uma tabela com número definido de linhas e colunas
   */
  insertTable(rows = 3, cols = 3) {
    let rowsHtml = '';
    for (let r = 0; r < rows; r++) {
      const isHeader = (r === 0);
      let cellsHtml = '';
      for (let c = 0; c < cols; c++) {
        if (isHeader) {
          cellsHtml += `<th style="border: 1px solid #cbd5e1; padding: 9px 12px; background: #f8fafc; font-weight: 600; text-align: left;">Coluna ${c + 1}</th>`;
        } else {
          cellsHtml += `<td style="border: 1px solid #cbd5e1; padding: 8px 12px;">Item ${r}-${c + 1}</td>`;
        }
      }
      rowsHtml += `<tr>${cellsHtml}</tr>`;
    }

    const tableHtml = `
      <table class="word-content-table" style="width: 100%; border-collapse: collapse; margin: 16px 0; border: 1px solid #cbd5e1; font-size: 13.5px;">
        <tbody>
          ${rowsHtml}
        </tbody>
      </table><p><br></p>
    `;

    document.execCommand('insertHTML', false, tableHtml);

    if (window.handleEditorInput) window.handleEditorInput();
    if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
    this.showToast(`📊 Tabela ${cols}x${rows} inserida com sucesso!`);
  },

  /**
   * Solicita linhas e colunas customizadas via prompt amigável
   */
  promptCustomTable() {
    const dropdown = document.getElementById('tableInsertDropdown');
    if (dropdown) dropdown.classList.add('hidden');

    const colsStr = prompt('Número de Colunas (1 a 15):', '4');
    if (!colsStr) return;
    const rowsStr = prompt('Número de Linhas (1 a 50):', '5');
    if (!rowsStr) return;

    const cols = Math.max(1, Math.min(15, parseInt(colsStr, 10) || 3));
    const rows = Math.max(1, Math.min(50, parseInt(rowsStr, 10) || 3));

    this.insertTable(rows, cols);
  },

  /**
   * Cria o Menu de Contexto HTML Flutuante da Tabela
   */
  createContextMenu() {
    let menu = document.getElementById('tableContextMenu');
    if (menu) return;

    menu = document.createElement('div');
    menu.id = 'tableContextMenu';
    menu.className = 'table-context-menu hidden';
    menu.innerHTML = `
      <div class="menu-section-title">
        <i class="fa-solid fa-table mr-1.5 text-blue-600"></i> Ferramentas de Tabela
      </div>

      <!-- Linhas -->
      <div class="menu-item" onclick="WordTableManager.insertRow('above')">
        <i class="fa-solid fa-arrow-up text-blue-600"></i> Inserir Linha Acima
      </div>
      <div class="menu-item" onclick="WordTableManager.insertRow('below')">
        <i class="fa-solid fa-arrow-down text-blue-600"></i> Inserir Linha Abaixo
      </div>
      <div class="menu-item text-red-600" onclick="WordTableManager.deleteRow()">
        <i class="fa-solid fa-trash-can text-red-500"></i> Excluir Linha
      </div>

      <div class="menu-divider"></div>

      <!-- Colunas -->
      <div class="menu-item" onclick="WordTableManager.insertColumn('left')">
        <i class="fa-solid fa-arrow-left text-blue-600"></i> Inserir Coluna à Esquerda
      </div>
      <div class="menu-item" onclick="WordTableManager.insertColumn('right')">
        <i class="fa-solid fa-arrow-right text-blue-600"></i> Inserir Coluna à Direita
      </div>
      <div class="menu-item text-red-600" onclick="WordTableManager.deleteColumn()">
        <i class="fa-solid fa-trash-can text-red-500"></i> Excluir Coluna
      </div>

      <div class="menu-divider"></div>

      <!-- Mesclagem -->
      <div class="menu-item" onclick="WordTableManager.mergeCells()">
        <i class="fa-regular fa-object-group text-indigo-600"></i> Mesclar Células
      </div>
      <div class="menu-item" onclick="WordTableManager.splitCell()">
        <i class="fa-regular fa-object-ungroup text-indigo-600"></i> Dividir Célula Mesclada
      </div>

      <div class="menu-divider"></div>

      <!-- Cor de Preenchimento -->
      <div class="menu-item-color-picker">
        <span class="text-xs font-semibold text-gray-700 dark:text-gray-300 mb-1 block">
          <i class="fa-solid fa-fill-drip mr-1 text-amber-500"></i> Preenchimento:
        </span>
        <div class="color-swatches">
          <button type="button" class="swatch-btn" style="background: transparent; border: 1px dashed #94a3b8;" title="Sem Preenchimento" onclick="WordTableManager.setCellBgColor('')"></button>
          <button type="button" class="swatch-btn" style="background: #f1f5f9;" title="Cinza Claro" onclick="WordTableManager.setCellBgColor('#f1f5f9')"></button>
          <button type="button" class="swatch-btn" style="background: #e0f2fe;" title="Azul Suave" onclick="WordTableManager.setCellBgColor('#e0f2fe')"></button>
          <button type="button" class="swatch-btn" style="background: #dcfce7;" title="Verde Suave" onclick="WordTableManager.setCellBgColor('#dcfce7')"></button>
          <button type="button" class="swatch-btn" style="background: #fef9c3;" title="Amarelo Suave" onclick="WordTableManager.setCellBgColor('#fef9c3')"></button>
          <button type="button" class="swatch-btn" style="background: #f3e8ff;" title="Roxo Suave" onclick="WordTableManager.setCellBgColor('#f3e8ff')"></button>
          <button type="button" class="swatch-btn" style="background: #fee2e2;" title="Coral Suave" onclick="WordTableManager.setCellBgColor('#fee2e2')"></button>
        </div>
      </div>

      <div class="menu-divider"></div>

      <!-- Bordas -->
      <div class="menu-item" onclick="WordTableManager.setTableBorders('all')">
        <i class="fa-solid fa-border-all text-gray-600"></i> Todas as Bordas
      </div>
      <div class="menu-item" onclick="WordTableManager.setTableBorders('outer')">
        <i class="fa-regular fa-square text-gray-600"></i> Apenas Borda Externa
      </div>
      <div class="menu-item" onclick="WordTableManager.setTableBorders('none')">
        <i class="fa-solid fa-border-none text-gray-400"></i> Sem Bordas
      </div>

      <div class="menu-divider"></div>

      <!-- Excluir Tabela Completa -->
      <div class="menu-item text-red-600 font-bold" onclick="WordTableManager.deleteTable()">
        <i class="fa-solid fa-table-cells-large text-red-600"></i> Excluir Tabela Completa
      </div>
    `;

    document.body.appendChild(menu);
  },

  /**
   * Abre o Menu de Contexto nas coordenadas do cursor
   */
  openContextMenu(e, cell) {
    this.activeCell = cell;
    this.activeTable = cell.closest('table');
    if (!this.selectedCells.has(cell)) {
      this.clearCellSelection();
      this.selectCell(cell);
    }

    const menu = document.getElementById('tableContextMenu');
    if (!menu) return;

    menu.classList.remove('hidden');

    const menuWidth = 240;
    const menuHeight = 440;
    let posX = e.clientX;
    let posY = e.clientY;

    if (posX + menuWidth > window.innerWidth) {
      posX = window.innerWidth - menuWidth - 10;
    }
    if (posY + menuHeight > window.innerHeight) {
      posY = Math.max(10, window.innerHeight - menuHeight - 10);
    }

    menu.style.left = `${posX}px`;
    menu.style.top = `${posY}px`;
  },

  closeContextMenu() {
    const menu = document.getElementById('tableContextMenu');
    if (menu) menu.classList.add('hidden');
  },

  selectCell(cell) {
    this.selectedCells.add(cell);
    cell.classList.add('table-cell-selected');
  },

  clearCellSelection() {
    this.selectedCells.forEach(c => c.classList.remove('table-cell-selected'));
    this.selectedCells.clear();
  },

  /**
   * Inserir Linha Acima / Abaixo
   */
  insertRow(direction = 'below') {
    if (!this.activeCell || !this.activeTable) return;
    const tr = this.activeCell.closest('tr');
    if (!tr) return;

    const colCount = tr.children.length;
    const newTr = document.createElement('tr');

    for (let i = 0; i < colCount; i++) {
      const newTd = document.createElement('td');
      newTd.style.cssText = 'border: 1px solid #cbd5e1; padding: 8px 12px;';
      newTd.innerHTML = '<br>';
      newTr.appendChild(newTd);
    }

    if (direction === 'above') {
      tr.before(newTr);
    } else {
      tr.after(newTr);
    }

    this.closeContextMenu();
    this.notifyUpdate('Linha inserida');
  },

  /**
   * Excluir Linha Atual
   */
  deleteRow() {
    if (!this.activeCell || !this.activeTable) return;
    const tr = this.activeCell.closest('tr');
    if (!tr) return;

    const tbody = tr.parentElement;
    tr.remove();

    if (!tbody.querySelector('tr')) {
      this.activeTable.remove();
    }

    this.closeContextMenu();
    this.notifyUpdate('Linha removida');
  },

  /**
   * Inserir Coluna à Esquerda / Direita
   */
  insertColumn(direction = 'right') {
    if (!this.activeCell || !this.activeTable) return;
    const tr = this.activeCell.closest('tr');
    const cellIndex = Array.from(tr.children).indexOf(this.activeCell);
    if (cellIndex === -1) return;

    const rows = Array.from(this.activeTable.querySelectorAll('tr'));
    rows.forEach((r, idx) => {
      const isHeader = (r.children[cellIndex] && r.children[cellIndex].tagName.toLowerCase() === 'th') || idx === 0;
      const newCell = document.createElement(isHeader ? 'th' : 'td');
      newCell.style.cssText = isHeader
        ? 'border: 1px solid #cbd5e1; padding: 9px 12px; background: #f8fafc; font-weight: 600;'
        : 'border: 1px solid #cbd5e1; padding: 8px 12px;';
      newCell.innerHTML = isHeader ? `Nova Col` : '<br>';

      const targetRef = r.children[cellIndex];
      if (targetRef) {
        if (direction === 'left') {
          targetRef.before(newCell);
        } else {
          targetRef.after(newCell);
        }
      } else {
        r.appendChild(newCell);
      }
    });

    this.closeContextMenu();
    this.notifyUpdate('Coluna inserida');
  },

  /**
   * Excluir Coluna Atual
   */
  deleteColumn() {
    if (!this.activeCell || !this.activeTable) return;
    const tr = this.activeCell.closest('tr');
    const cellIndex = Array.from(tr.children).indexOf(this.activeCell);
    if (cellIndex === -1) return;

    const rows = Array.from(this.activeTable.querySelectorAll('tr'));
    rows.forEach(r => {
      if (r.children[cellIndex]) {
        r.children[cellIndex].remove();
      }
    });

    // Se não sobraram colunas na tabela, remove-a
    if (tr.children.length === 0) {
      this.activeTable.remove();
    }

    this.closeContextMenu();
    this.notifyUpdate('Coluna removida');
  },

  /**
   * Mesclar Células Selecionadas (ou com a célula à direita)
   */
  mergeCells() {
    if (!this.activeCell || !this.activeTable) return;

    const cellsArr = Array.from(this.selectedCells);

    // Caso haja múltiplas células selecionadas
    if (cellsArr.length > 1) {
      const primaryCell = cellsArr[0];
      let combinedContent = primaryCell.innerHTML;

      for (let i = 1; i < cellsArr.length; i++) {
        const c = cellsArr[i];
        if (c.textContent.trim()) {
          combinedContent += ' ' + c.innerHTML;
        }
        c.remove();
      }

      primaryCell.innerHTML = combinedContent;
      primaryCell.colSpan = (primaryCell.colSpan || 1) + (cellsArr.length - 1);
      this.clearCellSelection();
      this.closeContextMenu();
      this.notifyUpdate('Células mescladas com sucesso');
      return;
    }

    // Mesclar célula única com a próxima à direita
    const nextCell = this.activeCell.nextElementSibling;
    if (nextCell) {
      if (nextCell.textContent.trim()) {
        this.activeCell.innerHTML += ' ' + nextCell.innerHTML;
      }
      const curColspan = parseInt(this.activeCell.getAttribute('colspan') || '1', 10);
      const nextColspan = parseInt(nextCell.getAttribute('colspan') || '1', 10);
      this.activeCell.setAttribute('colspan', curColspan + nextColspan);
      nextCell.remove();

      this.closeContextMenu();
      this.notifyUpdate('Célula mesclada com a adjacente');
    } else {
      alert('Não há célula à direita para mesclar.');
    }
  },

  /**
   * Dividir Célula Mesclada
   */
  splitCell() {
    if (!this.activeCell) return;
    const curColspan = parseInt(this.activeCell.getAttribute('colspan') || '1', 10);

    if (curColspan > 1) {
      this.activeCell.setAttribute('colspan', curColspan - 1);
      const newCell = document.createElement(this.activeCell.tagName);
      newCell.style.cssText = this.activeCell.style.cssText;
      newCell.innerHTML = '<br>';
      this.activeCell.after(newCell);

      this.closeContextMenu();
      this.notifyUpdate('Célula dividida com sucesso');
    } else {
      alert('A célula selecionada não está mesclada.');
    }
  },

  /**
   * Aplica Cor de Fundo na célula ou células selecionadas
   */
  setCellBgColor(color) {
    if (this.selectedCells.size > 0) {
      this.selectedCells.forEach(cell => {
        cell.style.backgroundColor = color;
      });
    } else if (this.activeCell) {
      this.activeCell.style.backgroundColor = color;
    }

    this.closeContextMenu();
    this.notifyUpdate('Cor de fundo aplicada');
  },

  /**
   * Estilo de Bordas da Tabela
   */
  setTableBorders(style) {
    if (!this.activeTable) return;
    const cells = this.activeTable.querySelectorAll('td, th');

    if (style === 'none') {
      this.activeTable.style.border = '1px dashed #cbd5e1';
      cells.forEach(c => c.style.border = 'none');
    } else if (style === 'outer') {
      this.activeTable.style.border = '2px solid #64748b';
      cells.forEach(c => c.style.border = 'none');
    } else {
      // all
      this.activeTable.style.border = '1px solid #cbd5e1';
      cells.forEach(c => c.style.border = '1px solid #cbd5e1');
    }

    this.closeContextMenu();
    this.notifyUpdate('Estilo de bordas atualizado');
  },

  /**
   * Excluir Tabela Inteira
   */
  deleteTable() {
    if (!this.activeTable) return;
    if (confirm('Tem certeza de que deseja excluir esta tabela?')) {
      this.activeTable.remove();
      this.activeCell = null;
      this.activeTable = null;
      this.closeContextMenu();
      this.notifyUpdate('Tabela excluída');
    }
  },

  notifyUpdate(msg) {
    if (window.handleEditorInput) window.handleEditorInput();
    if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
    this.showToast(`✓ ${msg}`);
  },

  showToast(msg) {
    if (window.DocxExporter && window.DocxExporter.showToast) {
      window.DocxExporter.showToast(msg);
    }
  }
};

window.WordTableManager = WordTableManager;
