/**
 * WordClone - Exportador Nativo para .DOCX (Office Open XML)
 * Utiliza docx.js para gerar binários .docx legítimos compatíveis com
 * Microsoft Word, Google Docs e LibreOffice sem qualquer alerta de corrupção.
 */

const DocxExporter = {
  /**
   * Converte o conteúdo HTML do editor em um arquivo .docx e dispara o download
   * @param {HTMLElement} editorEl - Elemento DOM do editor (#wordEditor)
   * @param {string} fileName - Nome do arquivo (ex: "MeuDocumento")
   */
  async export(editorEl, fileName = 'documento') {
    if (!window.docx) {
      alert('Erro: A biblioteca docx.js não foi carregada corretamente.');
      return;
    }

    const {
      Document,
      Packer,
      Paragraph,
      TextRun,
      HeadingLevel,
      Table,
      TableRow,
      TableCell,
      WidthType,
      BorderStyle,
      AlignmentType,
      UnderlineType,
      ImageRun,
      Header,
      Footer,
      PageNumber,
      PageBreak,
      InsertedTextRun,
      DeletedTextRun,
      CommentRangeStart,
      CommentRangeEnd,
      CommentReference,
      FootnoteReferenceRun,
      LevelFormat,
      PageOrientation
    } = window.docx;

    const lang = (typeof currentLang !== 'undefined' ? currentLang : (localStorage.getItem('officeclone_lang') || localStorage.getItem('office_lang') || localStorage.getItem('4u_lang') || 'pt'));
    const isEn = lang === 'en';
    const cleanTitle = (fileName || 'documento').replace(/[/\\?%*:|"<>]/g, '_').trim();
    this.showToast(isEn ? '⏳ Generating legitimate .DOCX file (Office Open XML)...' : '⏳ Gerando arquivo .DOCX legítimo (Office Open XML)...');

    try {
      const docChildren = [];
      const commentIdMap = {};
      const commentChildren = [];
      let nextCommentNum = 1;
      let nextRevNum = 1;

      const rawComments = (window.WordPro && Array.isArray(window.WordPro.comments)) ? window.WordPro.comments : [];
      rawComments.forEach(c => {
        const cid = nextCommentNum++;
        commentIdMap[c.id] = cid;
        commentChildren.push({
          id: cid,
          author: c.author || 'WordClone',
          date: new Date(),
          children: [new Paragraph({ children: [new TextRun({ text: c.text || '' })] })]
        });
      });

      const footnotesMap = {};
      const searchRoot = (window.WordPaginator && WordPaginator.container) ? WordPaginator.container : editorEl;
      if (searchRoot && searchRoot.querySelectorAll) {
        searchRoot.querySelectorAll('.word-footnotes-zone > div').forEach((entry, idx) => {
          const rawTxt = (entry.textContent || '').trim();
          const m = rawTxt.match(/^\[(\d+)\]\s*(.*)$/);
          const fnId = m ? parseInt(m[1], 10) : (idx + 1);
          const fnBody = m ? m[2] : rawTxt;
          if (fnBody) {
            footnotesMap[fnId] = {
              children: [new Paragraph({ children: [new TextRun({ text: fnBody, size: 20 })] })]
            };
          }
        });
      }

      const d = {
        Paragraph,
        TextRun,
        HeadingLevel,
        Table,
        TableRow,
        TableCell,
        WidthType,
        BorderStyle,
        AlignmentType,
        UnderlineType,
        ImageRun,
        PageBreak,
        InsertedTextRun,
        DeletedTextRun,
        CommentRangeStart,
        CommentRangeEnd,
        CommentReference,
        FootnoteReferenceRun,
        commentIdMap,
        nextRevId: () => nextRevNum++
      };

      const cleanForDocx = (rawNode) => {
        if (!rawNode || rawNode.nodeType !== Node.ELEMENT_NODE) return rawNode;
        if (rawNode.classList && (rawNode.classList.contains('word-watermark') || rawNode.classList.contains('word-footnotes-zone'))) return null;
        const cl = rawNode.cloneNode(true);
        cl.querySelectorAll('.word-watermark, .word-footnotes-zone, .resize-handle, .img-layout-btn, .img-layout-popover').forEach(x => x.remove());
        return cl;
      };

      if (window.WordPaginator && typeof WordPaginator.getAllPageNodes === 'function') {
        const pagesData = WordPaginator.getAllPageNodes();
        for (let pIdx = 0; pIdx < pagesData.length; pIdx++) {
          const page = pagesData[pIdx];
          for (const rawNode of page.nodes) {
            const node = cleanForDocx(rawNode);
            if (!node) continue;
            const parsed = await this.parseNode(node, d);
            if (parsed) {
              if (Array.isArray(parsed)) docChildren.push(...parsed);
              else docChildren.push(parsed);
            }
          }
        }
      } else {
        const childNodes = Array.from(editorEl.childNodes);
        for (const rawNode of childNodes) {
          const node = cleanForDocx(rawNode);
          if (!node) continue;
          const parsed = await this.parseNode(node, d);
          if (parsed) {
            if (Array.isArray(parsed)) docChildren.push(...parsed);
            else docChildren.push(parsed);
          }
        }
      }

      // Se nenhum elemento foi gerado, cria um parágrafo vazio
      if (docChildren.length === 0) {
        docChildren.push(new Paragraph({ children: [new TextRun('')] }));
      }

      // Configuração de Margens (ABNT padrão ou selecionada)
      const pageMarginTwips = (window.WordPaginator && WordPaginator.MARGIN_PRESETS[WordPaginator.currentPreset])
        ? WordPaginator.MARGIN_PRESETS[WordPaginator.currentPreset].twips
        : { top: 1701, left: 1701, bottom: 1134, right: 1134 }; // ABNT default

      const isLandscape = !!(document.querySelector('.word-page.page-landscape'));
      const pageSize = isLandscape && PageOrientation
        ? { width: 16838, height: 11906, orientation: PageOrientation.LANDSCAPE }
        : { width: 11906, height: 16838 };

      // Cria o documento oficial no padrão A4 com cabeçalho, rodapé e numeração oficial
      const isTitlePage = !!(window.WordPaginator && WordPaginator.differentFirstPage);
      const docOptions = {
        title: cleanTitle,
        description: isEn ? 'Document created in WordClone' : 'Documento criado no WordClone',
        creator: 'WordClone Suite',
        numbering: LevelFormat ? {
          config: [{
            reference: 'numbered-list',
            levels: [{
              level: 0,
              format: LevelFormat.DECIMAL,
              text: '%1.',
              alignment: AlignmentType.START,
              style: { paragraph: { indent: { left: 720, hanging: 360 } } }
            }]
          }]
        } : undefined,
        comments: commentChildren.length ? { children: commentChildren } : undefined,
        footnotes: Object.keys(footnotesMap).length ? footnotesMap : undefined,
        styles: {
          default: {
            document: {
              run: {
                font: 'Calibri',
                size: 24, // 12pt
                color: '000000'
              },
              paragraph: {
                spacing: { line: 276, after: 120 } // 1.15x spacing, 6pt after
              }
            }
          }
        },
        sections: [{
          properties: {
            titlePage: isTitlePage,
            page: {
              size: pageSize,
              margin: pageMarginTwips
            }
          },
          headers: (window.WordPaginator && WordPaginator.headerText) ? {
            first: isTitlePage ? new Header({ children: [] }) : undefined,
            default: new Header({
              children: [
                new Paragraph({
                  alignment: AlignmentType.RIGHT,
                  children: [new TextRun({ text: WordPaginator.headerText, size: 18, color: '888888' })]
                })
              ]
            })
          } : undefined,
          footers: {
            first: isTitlePage ? new Footer({ children: [] }) : undefined,
            default: new Footer({
              children: [
                new Paragraph({
                  alignment: AlignmentType.RIGHT,
                  children: [
                    new TextRun({ text: (window.WordPaginator && WordPaginator.footerText ? WordPaginator.footerText + ' | ' : '') + (isEn ? 'Page ' : 'Página '), size: 18, color: '888888' }),
                    PageNumber.CURRENT,
                    new TextRun({ text: isEn ? ' of ' : ' de ', size: 18, color: '888888' }),
                    PageNumber.TOTAL_PAGES
                  ]
                })
              ]
            })
          },
          children: docChildren
        }]
      };
      const doc = new Document(docOptions);

      // Empacota em Blob binário real
      const blob = await Packer.toBlob(doc);

      // Dispara o download com MIME type oficial da Microsoft
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${cleanTitle}.docx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);

      this.showToast('✅ Arquivo .DOCX baixado com sucesso!');
    } catch (err) {
      console.error('[DocxExporter] Erro ao exportar para .DOCX:', err);
      alert('Falha ao gerar o arquivo .DOCX: ' + err.message);
    }
  },

  /**
   * Converte um nó DOM em elemento docx correspondente
   */
  async parseNode(node, d) {
    if (node.nodeType === Node.TEXT_NODE) {
      const text = node.textContent;
      if (!text) return null;
      return new d.Paragraph({
        children: [new d.TextRun({ text })]
      });
    }

    if (node.nodeType !== Node.ELEMENT_NODE) return null;

    const tag = node.tagName.toLowerCase();

    // 1. TÍTULOS (H1 - H6)
    if (/^h[1-6]$/.test(tag)) {
      const level = parseInt(tag[1], 10);
      const headingMap = {
        1: d.HeadingLevel.HEADING_1,
        2: d.HeadingLevel.HEADING_2,
        3: d.HeadingLevel.HEADING_3,
        4: d.HeadingLevel.HEADING_4,
        5: d.HeadingLevel.HEADING_5,
        6: d.HeadingLevel.HEADING_6
      };

      const runs = this.parseInlineChildren(node, d, {
        bold: true,
        size: level === 1 ? 36 : (level === 2 ? 30 : (level === 3 ? 26 : 24)),
        color: level === 1 ? '185ABD' : '2E2E2E'
      });

      return new d.Paragraph({
        heading: headingMap[level],
        alignment: this.getAlignment(node, d),
        spacing: { before: 240, after: 120 },
        children: runs.length ? runs : [new d.TextRun({ text: node.textContent, bold: true })]
      });
    }

    // 2. TABELAS (inclui wrappers div que contenham apenas table)
    if (tag === 'table') {
      return this.parseTable(node, d);
    }
    if (node.classList && (node.classList.contains('word-page-break') || node.hasAttribute('data-manual-break'))) {
      return new d.Paragraph({ children: [new d.PageBreak()] });
    }
    if (tag === 'div' && node.children.length === 1 && node.firstElementChild.tagName.toLowerCase() === 'table') {
      return this.parseTable(node.firstElementChild, d);
    }

    // 2.1 CONTÊINER DE IMAGEM REDIMENSIONADA (WORD IMAGE WRAPPER)
    if (node.classList && node.classList.contains('word-image-wrapper')) {
      const img = node.querySelector('img');
      if (img) {
        const imageRun = await this.parseImage(img, d);
        if (imageRun) {
          let align = d.AlignmentType.CENTER;
          if (node.classList.contains('wrap-square-right') || (node.style.marginLeft && node.style.marginLeft === 'auto')) {
            align = d.AlignmentType.RIGHT;
          } else if (node.classList.contains('wrap-square') || (node.style.marginRight && node.style.marginRight === 'auto')) {
            align = d.AlignmentType.LEFT;
          }
          return new d.Paragraph({
            alignment: align,
            children: [imageRun]
          });
        }
      }
      return null;
    }

    // 3. LISTAS (UL, OL)
    if (tag === 'ul' || tag === 'ol') {
      const isOrdered = tag === 'ol';
      const items = Array.from(node.querySelectorAll(':scope > li'));
      const paragraphs = [];

      items.forEach((li, idx) => {
        const runs = this.parseInlineChildren(li, d);
        paragraphs.push(new d.Paragraph({
          bullet: isOrdered ? undefined : { level: 0 },
          numbering: isOrdered ? { reference: 'numbered-list', level: 0 } : undefined,
          children: runs.length ? runs : [new d.TextRun(li.textContent)]
        }));
      });

      return paragraphs;
    }

    // 4. CITAÇÃO (BLOCKQUOTE)
    if (tag === 'blockquote') {
      const runs = this.parseInlineChildren(node, d, { italics: true, color: '555555' });
      return new d.Paragraph({
        indent: { left: 720 },
        spacing: { before: 120, after: 120 },
        border: {
          left: { style: d.BorderStyle.SINGLE, size: 24, color: '185ABD', space: 10 }
        },
        children: runs.length ? runs : [new d.TextRun({ text: node.textContent, italics: true })]
      });
    }

    // 5. LINHA HORIZONTAL (HR)
    if (tag === 'hr') {
      return new d.Paragraph({
        border: {
          bottom: { style: d.BorderStyle.SINGLE, size: 6, color: 'CBD5E1', space: 1 }
        },
        spacing: { before: 180, after: 180 }
      });
    }

    // 6. IMAGENS ISOLADAS (IMG)
    if (tag === 'img') {
      const imageRun = await this.parseImage(node, d);
      if (imageRun) {
        return new d.Paragraph({
          alignment: d.AlignmentType.CENTER,
          children: [imageRun]
        });
      }
      return null;
    }

    // 7. PARÁGRAFO PADRÃO (P, DIV ou outro container)
    const runs = this.parseInlineChildren(node, d);
    const alignment = this.getAlignment(node, d);

    // Espaçamento entre linhas (1.0 = 240, 1.15 = 276, 1.5 ABNT = 360, 2.0 = 480 twips)
    let lineSpacing = 276;
    const lh = parseFloat(node.style.lineHeight);
    if (!isNaN(lh) && lh > 0) {
      lineSpacing = Math.round(lh * 240);
    }

    return new d.Paragraph({
      alignment: alignment,
      spacing: { after: 120, line: lineSpacing },
      children: runs.length ? runs : [new d.TextRun(node.textContent || '')]
    });
  },

  /**
   * Converte uma <table> HTML em docx.Table oficial
   */
  parseTable(tableEl, d) {
    const rows = [];
    const trEls = Array.from(tableEl.querySelectorAll('tr'));

    trEls.forEach((tr, rIdx) => {
      const cells = [];
      const cellEls = Array.from(tr.querySelectorAll('th, td'));

      cellEls.forEach((td) => {
        const isHeader = td.tagName.toLowerCase() === 'th' || !!td.closest('thead');
        const runs = this.parseInlineChildren(td, d, isHeader ? { bold: true } : {});
        const p = new d.Paragraph({
          children: runs.length ? runs : [new d.TextRun(td.textContent.trim())]
        });

        // Cor de fundo
        const bgHex = this.colorToHex(td.style.backgroundColor || (isHeader ? '#f1f5f9' : ''));
        const colSpan = parseInt(td.getAttribute('colspan'), 10) || 1;
        const rowSpan = parseInt(td.getAttribute('rowspan'), 10) || 1;

        cells.push(new d.TableCell({
          columnSpan: colSpan > 1 ? colSpan : undefined,
          rowSpan: rowSpan > 1 ? rowSpan : undefined,
          shading: bgHex ? { fill: bgHex } : undefined,
          margins: { top: 120, bottom: 120, left: 160, right: 160 },
          children: [p]
        }));
      });

      if (cells.length) {
        rows.push(new d.TableRow({ children: cells }));
      }
    });

    if (rows.length === 0) return null;

    return new d.Table({
      width: { size: 100, type: d.WidthType.PERCENTAGE },
      rows: rows
    });
  },

  /**
   * Converte tags e nós inline dentro de um parágrafo
   */
  parseInlineChildren(parentEl, d, inheritedStyles = {}) {
    const runs = [];

    const walk = (node, currentStyles) => {
      if (node.nodeType === Node.TEXT_NODE) {
        const text = node.textContent;
        if (!text) return;

        runs.push(new d.TextRun(Object.assign({}, currentStyles, { text })));
        return;
      }

      if (node.nodeType !== Node.ELEMENT_NODE) return;

      const tag = node.tagName.toLowerCase();

      // Quebra de linha
      if (tag === 'br') {
        runs.push(new d.TextRun({ break: 1 }));
        return;
      }

      // Imagem inline
      if (tag === 'img') {
        // As imagens são tratadas de forma síncrona se forem base64
        const imgRun = this.parseImageSync(node, d);
        if (imgRun) runs.push(imgRun);
        return;
      }

      // Nota de rodapé
      if (node.classList && node.classList.contains('word-fn-ref') && d.FootnoteReferenceRun) {
        const fnNum = parseInt(node.getAttribute('data-fn-num') || (node.textContent || '').replace(/\D+/g, ''), 10);
        if (fnNum > 0) {
          runs.push(new d.FootnoteReferenceRun(fnNum));
          return;
        }
      }

      // Controle de alterações: Inserção
      if ((tag === 'ins' || (node.classList && node.classList.contains('word-track-ins'))) && d.InsertedTextRun) {
        const revId = d.nextRevId ? d.nextRevId() : 1;
        const text = node.textContent || '';
        if (text) {
          runs.push(new d.InsertedTextRun(Object.assign({}, currentStyles, {
            id: revId,
            author: 'WordClone',
            date: new Date().toISOString(),
            text
          })));
        }
        return;
      }

      // Controle de alterações: Exclusão
      if ((tag === 'del' || (node.classList && node.classList.contains('word-track-del'))) && d.DeletedTextRun) {
        const revId = d.nextRevId ? d.nextRevId() : 1;
        const text = node.textContent || '';
        if (text) {
          runs.push(new d.DeletedTextRun({
            id: revId,
            author: 'WordClone',
            date: new Date().toISOString(),
            text
          }));
        }
        return;
      }

      // Comentário ancorado
      if (node.classList && node.classList.contains('word-comment-mark') && d.CommentRangeStart && d.CommentRangeEnd && d.CommentReference) {
        const cIdAttr = node.getAttribute('data-comment-id');
        const numericId = cIdAttr && d.commentIdMap ? d.commentIdMap[cIdAttr] : null;
        if (numericId) {
          runs.push(new d.CommentRangeStart(numericId));
          Array.from(node.childNodes).forEach(child => walk(child, currentStyles));
          runs.push(new d.CommentRangeEnd(numericId));
          runs.push(new d.CommentReference(numericId));
          return;
        }
      }

      // Herança de estilos
      const newStyles = Object.assign({}, currentStyles);

      if (tag === 'b' || tag === 'strong' || node.style.fontWeight === 'bold' || parseInt(node.style.fontWeight, 10) >= 600) {
        newStyles.bold = true;
      }
      if (tag === 'i' || tag === 'em' || node.style.fontStyle === 'italic') {
        newStyles.italics = true;
      }
      if (tag === 'u' || (node.style.textDecoration && node.style.textDecoration.includes('underline'))) {
        newStyles.underline = { type: d.UnderlineType.SINGLE };
      }
      if (tag === 's' || tag === 'strike' || tag === 'del' || (node.style.textDecoration && node.style.textDecoration.includes('line-through'))) {
        newStyles.strike = true;
      }
      if (tag === 'sub') {
        newStyles.subScript = true;
      }
      if (tag === 'sup') {
        newStyles.superScript = true;
      }

      // Cor do texto
      const color = node.style.color || node.getAttribute('color');
      const hex = this.colorToHex(color);
      if (hex) newStyles.color = hex;

      // Cor de realce (highlight)
      const bgColor = node.style.backgroundColor || (tag === 'mark' ? '#ffff00' : '');
      const bgHex = this.colorToHex(bgColor);
      if (bgHex) {
        newStyles.shading = { fill: bgHex };
      }

      // Família da fonte
      if (node.style.fontFamily) {
        const fontClean = node.style.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
        if (fontClean) newStyles.font = fontClean;
      }

      // Tamanho da fonte
      if (node.style.fontSize) {
        const px = parseFloat(node.style.fontSize);
        if (!isNaN(px) && px > 0) {
          newStyles.size = Math.round(px * 1.5); // px para half-points (aprox)
        }
      }

      for (const child of node.childNodes) {
        walk(child, newStyles);
      }
    };

    for (const child of parentEl.childNodes) {
      walk(child, inheritedStyles);
    }

    return runs;
  },

  /**
   * Converte imagem base64 em ImageRun docx
   */
  async parseImage(imgEl, d) {
    try {
      const src = imgEl.src;
      if (!src) return null;

      let uint8;
      if (src.startsWith('data:image/')) {
        const base64Data = src.split(',')[1];
        uint8 = this.base64ToUint8(base64Data);
      } else {
        // Tenta baixar se for URL pública
        const res = await fetch(src);
        const arrayBuf = await res.arrayBuffer();
        uint8 = new Uint8Array(arrayBuf);
      }

      const userW = parseInt(imgEl.style.width, 10) || imgEl.width || imgEl.naturalWidth || 400;
      const naturalRatio = (imgEl.naturalHeight && imgEl.naturalWidth) ? (imgEl.naturalHeight / imgEl.naturalWidth) : 0.75;
      const userH = parseInt(imgEl.style.height, 10) || Math.round(userW * naturalRatio);

      const w = Math.max(40, Math.min(560, userW));
      const h = Math.max(30, Math.min(750, userH));
      const imgType = this.detectImageType(src, uint8);

      return new d.ImageRun({
        data: uint8,
        type: imgType,
        transformation: { width: w, height: h }
      });
    } catch (e) {
      console.warn('[DocxExporter] Não foi possível embutir imagem:', e);
      return null;
    }
  },

  detectImageType(src, uint8) {
    if (typeof src === 'string') {
      const m = src.match(/^data:image\/(png|jpe?g|gif|bmp)/i);
      if (m) return m[1].toLowerCase() === 'jpeg' ? 'jpg' : m[1].toLowerCase();
      if (/\.jpe?g(\?|$)/i.test(src)) return 'jpg';
      if (/\.gif(\?|$)/i.test(src)) return 'gif';
      if (/\.bmp(\?|$)/i.test(src)) return 'bmp';
    }
    if (uint8 && uint8.length >= 4) {
      if (uint8[0] === 0xFF && uint8[1] === 0xD8) return 'jpg';
      if (uint8[0] === 0x47 && uint8[1] === 0x49 && uint8[2] === 0x46) return 'gif';
      if (uint8[0] === 0x42 && uint8[1] === 0x4D) return 'bmp';
    }
    return 'png';
  },

  parseImageSync(imgEl, d) {
    try {
      const src = imgEl.src;
      if (!src || !src.startsWith('data:image/')) return null;
      const base64Data = src.split(',')[1];
      const uint8 = this.base64ToUint8(base64Data);
      const w = Math.min(500, imgEl.width || 350);
      const h = imgEl.height || 250;
      const imgType = this.detectImageType(src, uint8);
      return new d.ImageRun({
        data: uint8,
        type: imgType,
        transformation: { width: w, height: h }
      });
    } catch {
      return null;
    }
  },

  /**
   * Detecta alinhamento de texto (Esquerda, Centro, Direita, Justificado)
   */
  getAlignment(node, d) {
    const align = (node.style.textAlign || node.getAttribute('align') || '').toLowerCase();
    if (align === 'center') return d.AlignmentType.CENTER;
    if (align === 'right') return d.AlignmentType.RIGHT;
    if (align === 'justify') return d.AlignmentType.JUSTIFIED;
    return d.AlignmentType.LEFT;
  },

  /**
   * Converte cores (#hex, rgb) para hex de 6 caracteres (sem #)
   */
  colorToHex(color) {
    if (!color || color === 'transparent' || color === 'inherit') return undefined;
    color = color.trim().toLowerCase();

    if (color.startsWith('#')) {
      const raw = color.replace('#', '');
      if (raw.length === 3) {
        return raw.split('').map(c => c + c).join('').toUpperCase();
      }
      return raw.substring(0, 6).toUpperCase();
    }

    const rgbMatch = color.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
    if (rgbMatch) {
      const r = parseInt(rgbMatch[1], 10).toString(16).padStart(2, '0');
      const g = parseInt(rgbMatch[2], 10).toString(16).padStart(2, '0');
      const b = parseInt(rgbMatch[3], 10).toString(16).padStart(2, '0');
      return (r + g + b).toUpperCase();
    }

    const nameMap = {
      black: '000000',
      white: 'FFFFFF',
      red: 'FF0000',
      green: '008000',
      blue: '0000FF',
      yellow: 'FFFF00',
      gray: '808080'
    };
    return nameMap[color];
  },

  base64ToUint8(base64) {
    const binary = atob(base64);
    const len = binary.length;
    const bytes = new Uint8Array(len);
    for (let i = 0; i < len; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    return bytes;
  },

  showToast(msg) {
    let toast = document.getElementById('wordDocxToast');
    if (!toast) {
      toast = document.createElement('div');
      toast.id = 'wordDocxToast';
      toast.style.cssText = `
        position: fixed;
        bottom: 28px;
        right: 28px;
        background: #185abd;
        color: #ffffff;
        padding: 12px 20px;
        border-radius: 8px;
        font-size: 13px;
        font-weight: 600;
        box-shadow: 0 4px 16px rgba(0,0,0,0.3);
        z-index: 10000;
        transition: all 0.3s ease;
        display: flex;
        align-items: center;
        gap: 8px;
      `;
      document.body.appendChild(toast);
    }
    toast.textContent = msg;
    toast.style.opacity = '1';
    toast.style.transform = 'translateY(0)';
    setTimeout(() => {
      toast.style.opacity = '0';
      toast.style.transform = 'translateY(10px)';
    }, 3500);
  }
};

window.DocxExporter = DocxExporter;
