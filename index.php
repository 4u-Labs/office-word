<?php
header("Cache-Control: no-cache, no-store, must-revalidate");
$assetVersion = time();
?>
<!DOCTYPE html>
<html lang="pt-BR" class="h-full">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no, viewport-fit=cover">
    <title>Documento1 - WordClone Pro</title>
    <link rel="icon" type="image/png" sizes="32x32" href="/favicon-32x32.png?v=20261120-2">
    <link rel="icon" type="image/x-icon" href="/favicon.ico?v=20261120-2">
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <script src="https://cdn.tailwindcss.com"></script>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Lora:ital,wght@0,400;0,700;1,400&family=JetBrains+Mono:wght@400;500&display=swap" rel="stylesheet">
    
    <!-- Mammoth.js para leitura e importacao nativa de .DOCX -->
    <script src="https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.6.0/mammoth.browser.min.js"></script>

    <!-- docx.js para geracao legitima de binarios .DOCX (Office Open XML) -->
    <script src="js/docx.umd.js?v=<?= $assetVersion ?>"></script>
    <script src="../js/jszip.min.js?v=<?= $assetVersion ?>"></script>
    <script src="js/docx-exporter.js?v=<?= $assetVersion ?>"></script>
    <!-- Paginador A4 Real, Cabecalho/Rodape e Reguas Interativas ABNT -->
    <script src="js/paginator.js?v=<?= $assetVersion ?>"></script>
    <!-- Gestor de Tabelas Dinamicas e Menu de Contexto -->
    <script src="js/table-manager.js?v=<?= $assetVersion ?>"></script>
    <!-- Gestor de Imagens com Drag & Drop, Redimensionamento e Quebra de Texto -->
    <script src="js/image-manager.js?v=<?= $assetVersion ?>"></script>
    <!-- Controles Tipograficos Profissionais, Pincel e Localizar/Substituir -->
    <script src="js/typography-manager.js?v=<?= $assetVersion ?>"></script>
    <!-- Inteligencia Artificial: Prompt-to-Doc, Assistente Editorial, Tom e Resumo -->
    <script src="../js/office-local-ai-core.js?v=<?= $assetVersion ?>"></script>
    <script src="js/word-local-ai.js?v=<?= $assetVersion ?>"></script>
    <script src="js/ai-assistant.js?v=<?= $assetVersion ?>"></script>
    <!-- Google Identity Services (OAuth 2.0 Oficial 4U) -->
    <script src="https://accounts.google.com/gsi/client" async defer></script>
    <!-- Módulo de Autenticação Google & Gestão de Créditos 4U -->
    <script src="js/google-auth.js?v=<?= $assetVersion ?>"></script>
    <script src="../js/office-cloud.js?v=<?= $assetVersion ?>"></script>
    <script src="js/word-pro.js?v=<?= $assetVersion ?>"></script>

    <style>
        * { box-sizing: border-box !important; margin: 0; padding: 0; font-family: 'Segoe UI', -apple-system, BlinkMacSystemFont, sans-serif; }
        
        :root {
            --primary: #185abd;
            --primary-hover: #104a9b;
            --ribbon-bg: #f3f3f3;
            --border-color: #e1dfdd;
            --text-color: #323130;
            --page-bg: #edebe9;
            --toolbar-hover: #edebe9;
            --toolbar-active: #c7e0f4;
        }

        .dark-mode {
            --primary: #2899f5;
            --primary-hover: #0078d4;
            --ribbon-bg: #201f1e;
            --border-color: #3b3a39;
            --text-color: #f3f2f1;
            --page-bg: #11100f;
            --toolbar-hover: #292827;
            --toolbar-active: #323130;
        }

        html, body { height: 100vh; overflow: hidden; max-width: 100%; }
        body { height: 100vh; display: flex; flex-direction: column; overflow: hidden; background: var(--page-bg); color: var(--text-color); }
        
        /* Title Bar */
        .title-bar { background: var(--ribbon-bg); border-bottom: 1px solid var(--border-color); min-height: 40px; display: flex; align-items: center; padding: 0 8px; flex-shrink: 0; gap: 6px; }
        
        /* Ribbon Tabs */
        .ribbon-tabs { background: var(--ribbon-bg); border-bottom: 1px solid var(--border-color); display: flex; align-items: flex-end; padding: 0 10px; height: 32px; gap: 2px; }
        .ribbon-tab { padding: 5px 14px; font-size: 12.5px; font-weight: 500; cursor: pointer; border-radius: 4px 4px 0 0; border: 1px solid transparent; border-bottom: none; color: var(--text-color); transition: all 0.15s; }
        .ribbon-tab:hover { background: rgba(0,0,0,0.04); }
        .ribbon-tab.active { background: #ffffff; border-color: var(--border-color); border-bottom: 1px solid #ffffff; font-weight: 600; color: var(--primary); margin-bottom: -1px; }
        .dark-mode .ribbon-tab.active { background: #2b2b2b; border-bottom-color: #2b2b2b; }
        .ribbon-tab.file-btn { background: var(--primary); color: #ffffff !important; font-weight: 700; border-radius: 4px; padding: 4px 14px; margin-right: 6px; margin-bottom: 2px; }
        .ribbon-tab.file-btn:hover { background: var(--primary-hover); }

        /* Ribbon Toolbar Content */
        .ribbon-content { background: #ffffff; border-bottom: 1px solid var(--border-color); height: 86px; display: flex; align-items: center; padding: 4px 12px; gap: 12px; overflow-x: auto; flex-shrink: 0; }
        .dark-mode .ribbon-content { background: #2b2b2b; }
        .ribbon-group { display: flex; flex-direction: column; justify-content: space-between; height: 100%; padding: 0 6px; border-right: 1px solid var(--border-color); flex-shrink: 0; }
        .ribbon-group-content { display: flex; align-items: center; gap: 4px; flex: 1; }
        .ribbon-group-label { font-size: 10px; color: #8a8886; text-align: center; font-weight: 500; text-transform: uppercase; letter-spacing: 0.5px; }

        /* Toolbar Button */
        .tool-btn { width: 28px; height: 28px; border: 1px solid transparent; background: transparent; border-radius: 4px; cursor: pointer; display: flex; align-items: center; justify-content: center; color: var(--text-color); font-size: 13px; transition: all 0.15s; }
        .tool-btn:hover { background: var(--toolbar-hover); }
        .tool-btn.active { background: var(--toolbar-active); border-color: #a6c8e0; color: var(--primary); }
        .tool-btn-lg { height: 56px; padding: 4px 8px; border-radius: 4px; border: 1px solid transparent; background: transparent; cursor: pointer; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 3px; font-size: 11px; color: var(--text-color); transition: all 0.15s; }
        .tool-btn-lg:hover { background: var(--toolbar-hover); }

        /* Color Split Buttons (Font Color & Highlight Color) */
        .color-split-btn {
            display: inline-flex;
            align-items: center;
            height: 28px;
            border-radius: 4px;
            border: 1px solid transparent;
            position: relative;
            box-sizing: border-box;
            transition: all 0.15s ease;
        }
        .color-split-btn:hover {
            background: var(--toolbar-hover);
            border-color: #cbd5e1;
        }
        .dark-mode .color-split-btn:hover {
            background: #334155;
            border-color: #475569;
        }
        .tool-btn-split-main {
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            width: 22px;
            height: 26px;
            background: transparent;
            border: none;
            cursor: pointer;
            padding: 0;
            color: var(--text-color);
            border-radius: 3px 0 0 3px;
        }
        .tool-btn-split-main:hover {
            background: rgba(0, 0, 0, 0.05);
        }
        .dark-mode .tool-btn-split-main:hover {
            background: rgba(255, 255, 255, 0.1);
        }
        .tool-btn-split-arrow {
            display: flex;
            align-items: center;
            justify-content: center;
            width: 14px;
            height: 26px;
            background: transparent;
            border: none;
            border-left: 1px solid rgba(0, 0, 0, 0.1);
            cursor: pointer;
            padding: 0;
            color: var(--text-color);
            border-radius: 0 3px 3px 0;
            font-size: 8px;
            opacity: 0.7;
        }
        .tool-btn-split-arrow:hover {
            opacity: 1;
            background: rgba(0, 0, 0, 0.05);
        }
        .dark-mode .tool-btn-split-arrow {
            border-left-color: rgba(255, 255, 255, 0.15);
        }
        .dark-mode .tool-btn-split-arrow:hover {
            background: rgba(255, 255, 255, 0.1);
        }
        .font-color-icon-wrap {
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            line-height: 1;
            gap: 1px;
        }
        .font-color-letter {
            font-size: 13px;
            font-weight: 800;
            font-family: inherit;
            line-height: 1;
        }
        .font-color-stripe {
            display: block;
            width: 14px;
            height: 3px;
            border-radius: 1px;
        }
        .word-color-dropdown {
            position: absolute;
            top: 100%;
            left: 0;
            z-index: 1200;
            margin-top: 4px;
            background: #ffffff;
            border: 1px solid #cbd5e1;
            border-radius: 6px;
            box-shadow: 0 8px 20px rgba(0, 0, 0, 0.15);
            padding: 8px;
            width: 200px;
        }
        .dark-mode .word-color-dropdown {
            background: #1e293b;
            border-color: #334155;
            color: #f8fafc;
        }
        .color-palette-title {
            font-size: 10px;
            font-weight: 700;
            text-transform: uppercase;
            color: #64748b;
            margin-bottom: 6px;
            letter-spacing: 0.5px;
        }
        .dark-mode .color-palette-title {
            color: #94a3b8;
        }
        .color-grid {
            display: grid;
            grid-template-columns: repeat(6, 1fr);
            gap: 4px;
            margin-bottom: 8px;
        }
        .color-chip {
            width: 24px;
            height: 24px;
            border-radius: 4px;
            border: 1px solid rgba(0, 0, 0, 0.15);
            cursor: pointer;
            transition: transform 0.1s, box-shadow 0.1s;
            padding: 0;
            box-sizing: border-box;
        }
        .color-chip:hover {
            transform: scale(1.15);
            box-shadow: 0 2px 6px rgba(0, 0, 0, 0.25);
            z-index: 2;
        }

        /* Ruler Métrica Interativa (0 a 21 cm A4) */
        .ruler { background: #faf9f8; border-bottom: 1px solid var(--border-color); height: 26px; display: flex; align-items: center; justify-content: center; user-select: none; overflow: hidden; position: relative; }
        .dark-mode .ruler { background: #1e293b; }
        .ruler-track { height: 100%; display: flex; position: relative; background: #f1f5f9; border-left: 1px solid #cbd5e1; border-right: 1px solid #cbd5e1; }
        .dark-mode .ruler-track { background: #0f172a; border-color: #334155; }
        .ruler-cm-mark { height: 100%; display: flex; align-items: flex-end; justify-content: space-between; position: relative; box-sizing: border-box; background: #ffffff; border-right: 1px solid #e2e8f0; }
        .dark-mode .ruler-cm-mark { background: #1e293b; border-color: #334155; }
        .ruler-margin-zone { background: #cbd5e1 !important; opacity: 0.65; }
        .dark-mode .ruler-margin-zone { background: #475569 !important; opacity: 0.7; }
        .ruler-tick { width: 1px; background: #94a3b8; }
        .ruler-tick.major { height: 12px; }
        .ruler-tick.half { height: 6px; }
        .ruler-num { font-size: 9px; font-weight: 700; color: #64748b; position: absolute; top: 2px; left: 2px; }
        .ruler-pin { position: absolute; top: 0; bottom: 0; width: 2px; background: #185abd; z-index: 10; cursor: ew-resize; }
        .ruler-pin .pin-head { position: absolute; top: -2px; left: -5px; font-size: 11px; color: #185abd; line-height: 1; }

        /* Estrutura de Páginas A4 (210mm x 297mm) */
        .pages-container { display: flex; flex-direction: column; align-items: center; gap: 28px; padding: 16px 0 64px 0; width: 100%; }
        .word-page {
            width: 794px;
            height: 1123px;
            min-height: 1123px;
            max-height: 1123px;
            background: #ffffff;
            color: #000000;
            box-shadow: 0 4px 24px rgba(0, 0, 0, 0.16), 0 1px 4px rgba(0, 0, 0, 0.08);
            border-radius: 2px;
            margin: 0 auto;
            position: relative;
            display: flex;
            flex-direction: column;
            box-sizing: border-box;
            overflow: hidden;
            transition: box-shadow 0.2s;
        }
        .dark-mode .word-page.dark-page { background: #18181b; color: #f4f4f5; }

        /* Área de Cabeçalho */
        .page-header-zone {
            height: var(--margin-top, 113px);
            padding: 18px var(--margin-right, 76px) 8px var(--margin-left, 113px);
            display: flex;
            align-items: flex-end;
            position: relative;
            user-select: none;
            cursor: pointer;
            border-bottom: 1.5px dashed transparent;
            transition: all 0.2s ease;
            flex-shrink: 0;
        }
        .page-header-content {
            width: 100%;
            font-size: 11px;
            color: #94a3b8;
            outline: none;
            min-height: 16px;
            text-align: right;
            border-bottom: 1px solid transparent;
        }

        /* Corpo Útil da Folha */
        .page-body-zone {
            flex: 1;
            padding: 0 var(--margin-right, 76px) 0 var(--margin-left, 113px);
            outline: none;
            font-size: 14px;
            line-height: 1.6;
            overflow: hidden;
            box-sizing: border-box;
            color: #1e293b;
        }
        .dark-mode .page-body-zone {
            color: #f1f5f9;
        }

        /* Parágrafos e blocos padrão */
        .page-body-zone p,
        .page-body-zone div:not(.word-image-wrapper):not(.table-container) {
            margin-bottom: 0.5em;
        }

        /* Títulos (Headings) - Sincronizado com DOCX Exporter e ABNT/Word */
        .page-body-zone h1 {
            display: block !important;
            font-size: 26px !important;
            font-weight: 800 !important;
            color: #185abd !important;
            margin-top: 18px !important;
            margin-bottom: 8px !important;
            line-height: 1.3 !important;
        }
        .dark-mode .page-body-zone h1 {
            color: #60a5fa !important;
        }

        .page-body-zone h2 {
            display: block !important;
            font-size: 20px !important;
            font-weight: 700 !important;
            color: #1e40af !important;
            margin-top: 14px !important;
            margin-bottom: 6px !important;
            line-height: 1.35 !important;
        }
        .dark-mode .page-body-zone h2 {
            color: #93c5fd !important;
        }

        .page-body-zone h3 {
            display: block !important;
            font-size: 16px !important;
            font-weight: 600 !important;
            color: #334155 !important;
            margin-top: 10px !important;
            margin-bottom: 4px !important;
            line-height: 1.4 !important;
        }
        .dark-mode .page-body-zone h3 {
            color: #cbd5e1 !important;
        }

        /* Listas com Marcadores (Unordered Lists) */
        .page-body-zone ul {
            display: block !important;
            list-style-type: disc !important;
            margin: 8px 0 !important;
            padding-left: 28px !important;
        }
        .page-body-zone ul ul {
            list-style-type: circle !important;
            margin: 4px 0 !important;
            padding-left: 24px !important;
        }
        .page-body-zone ul ul ul {
            list-style-type: square !important;
        }

        /* Listas Numeradas (Ordered Lists) */
        .page-body-zone ol {
            display: block !important;
            list-style-type: decimal !important;
            margin: 8px 0 !important;
            padding-left: 28px !important;
        }
        .page-body-zone ol ol {
            list-style-type: lower-alpha !important;
            margin: 4px 0 !important;
            padding-left: 24px !important;
        }
        .page-body-zone ol ol ol {
            list-style-type: lower-roman !important;
        }

        /* Itens de Lista */
        .page-body-zone li {
            display: list-item !important;
            margin-bottom: 4px !important;
            line-height: 1.6 !important;
            padding-left: 2px !important;
        }

        /* Citação (Blockquote) */
        .page-body-zone blockquote {
            display: block !important;
            margin: 10px 0 !important;
            padding: 8px 16px !important;
            border-left: 4px solid #185abd !important;
            background: rgba(24, 90, 189, 0.04) !important;
            color: #475569 !important;
            font-style: italic !important;
            border-radius: 0 4px 4px 0 !important;
        }
        .dark-mode .page-body-zone blockquote {
            border-left-color: #60a5fa !important;
            background: rgba(96, 165, 250, 0.08) !important;
            color: #94a3b8 !important;
        }

        /* Área de Rodapé */
        .page-footer-zone {
            height: var(--margin-bottom, 76px);
            padding: 8px var(--margin-right, 76px) 18px var(--margin-left, 113px);
            display: flex;
            align-items: flex-start;
            justify-content: space-between;
            position: relative;
            user-select: none;
            cursor: pointer;
            border-top: 1.5px dashed transparent;
            transition: all 0.2s ease;
            flex-shrink: 0;
        }
        .page-footer-content { font-size: 11px; color: #94a3b8; outline: none; min-height: 16px; }
        .page-number-display { font-size: 11px; font-weight: 600; color: #94a3b8; margin-left: auto; font-family: inherit; }

        /* Modo de Edição de Cabeçalho e Rodapé */
        .editing-hf .page-header-zone { border-bottom-color: #185abd !important; background: rgba(24, 90, 189, 0.04); }
        .editing-hf .page-header-zone::before {
            content: 'Cabeçalho - Seção 1';
            position: absolute;
            top: 6px;
            left: var(--margin-left, 113px);
            background: #185abd;
            color: #ffffff;
            font-size: 9px;
            font-weight: 700;
            padding: 1px 7px;
            border-radius: 3px;
            letter-spacing: 0.5px;
            text-transform: uppercase;
        }
        .editing-hf .page-footer-zone { border-top-color: #185abd !important; background: rgba(24, 90, 189, 0.04); }
        .editing-hf .page-footer-zone::before {
            content: 'Rodapé - Seção 1';
            position: absolute;
            bottom: 6px;
            left: var(--margin-left, 113px);
            background: #185abd;
            color: #ffffff;
            font-size: 9px;
            font-weight: 700;
            padding: 1px 7px;
            border-radius: 3px;
            letter-spacing: 0.5px;
            text-transform: uppercase;
        }
        .editing-hf .page-body-zone { opacity: 0.35; pointer-events: none; }
        .editing-hf .page-header-content, .editing-hf .page-footer-content { color: #0f172a; border-bottom-color: rgba(24, 90, 189, 0.4); }
        .dark-mode.editing-hf .page-header-content, .dark-mode.editing-hf .page-footer-content { color: #f1f5f9; }

        /* Barra Flutuante de Cabeçalho e Rodapé */
        .hf-floating-toolbar {
            position: fixed;
            top: 130px;
            left: 50%;
            transform: translateX(-50%);
            background: #ffffff;
            border: 1px solid #185abd;
            border-radius: 30px;
            padding: 6px 18px;
            display: flex;
            align-items: center;
            gap: 16px;
            box-shadow: 0 8px 30px rgba(24, 90, 189, 0.25);
            z-index: 1000;
            animation: fadeInDown 0.2s ease-out;
        }
        .dark-mode .hf-floating-toolbar { background: #1e293b; border-color: #3b82f6; color: #f8fafc; }
        .hf-tb-info { font-size: 12px; font-weight: 700; color: #185abd; display: flex; align-items: center; gap: 6px; }
        .dark-mode .hf-tb-info { color: #60a5fa; }
        .hf-tb-actions { display: flex; align-items: center; gap: 8px; }
        .btn-hf-item { background: #f1f5f9; border: 1px solid #cbd5e1; padding: 4px 10px; border-radius: 16px; font-size: 11px; font-weight: 600; cursor: pointer; transition: all 0.15s; }
        .btn-hf-item:hover { background: #e2e8f0; border-color: #94a3b8; }
        .dark-mode .btn-hf-item { background: #334155; border-color: #475569; color: #f8fafc; }
        .btn-hf-close { background: #185abd; color: #ffffff; border: none; padding: 5px 14px; border-radius: 16px; font-size: 11px; font-weight: 700; cursor: pointer; transition: background 0.15s; }
        .btn-hf-close:hover { background: #104a9b; }

        @keyframes fadeInDown {
            from { opacity: 0; transform: translate(-50%, -10px); }
            to { opacity: 1; transform: translate(-50%, 0); }
        }

        /* Focus Mode */
        .focus-mode .title-bar, .focus-mode .ribbon-tabs, .focus-mode .ribbon-content, .focus-mode .ruler, .focus-mode footer { display: none !important; }
        .focus-mode main { background: #000000 !important; padding: 24px 0 !important; }

        /* Styles Box Cards */
        .style-card { padding: 4px 10px; border: 1px solid var(--border-color); border-radius: 4px; cursor: pointer; text-align: center; min-width: 64px; background: transparent; transition: 0.15s; color: var(--text-color); user-select: none; }
        .style-card:hover { border-color: var(--primary); background: var(--toolbar-hover); }
        .style-card.active { border-color: #185abd !important; background: rgba(24, 90, 189, 0.08) !important; box-shadow: 0 0 0 1px #185abd inset !important; }
        .dark-mode .style-card.active { border-color: #60a5fa !important; background: rgba(96, 165, 250, 0.15) !important; box-shadow: 0 0 0 1px #60a5fa inset !important; }
        /* Tabelas Dinâmicas */
        .word-content-table { border-collapse: collapse; width: 100%; margin: 16px 0; border: 1px solid #cbd5e1; }
        .word-content-table th, .word-content-table td { border: 1px solid #cbd5e1; padding: 8px 12px; position: relative; }
        .word-content-table th { background: #f8fafc; font-weight: 600; text-align: left; }
        .dark-mode .word-content-table th { background: #1e293b; color: #f1f5f9; border-color: #334155; }
        .dark-mode .word-content-table td { border-color: #334155; }
        .table-cell-selected { outline: 2px solid #2563eb !important; background-color: rgba(37, 99, 235, 0.12) !important; }

        /* Dropdown da Grade de Inserção de Tabela */
        .table-insert-dropdown {
            position: absolute;
            background: #ffffff;
            border: 1px solid #cbd5e1;
            border-radius: 8px;
            box-shadow: 0 10px 30px rgba(0, 0, 0, 0.2);
            padding: 12px;
            z-index: 1050;
            width: 220px;
        }
        .dark-mode .table-insert-dropdown { background: #1e293b; border-color: #334155; color: #f8fafc; }
        .grid-size-label { font-size: 11px; font-weight: 700; color: #185abd; margin-bottom: 8px; display: block; text-align: center; }
        .dark-mode .grid-size-label { color: #60a5fa; }
        .table-grid-matrix { display: grid; grid-template-columns: repeat(10, 16px); gap: 3px; justify-content: center; margin-bottom: 8px; }
        .grid-cell-box { width: 16px; height: 16px; border: 1px solid #cbd5e1; border-radius: 2px; background: #ffffff; cursor: pointer; transition: all 0.1s; }
        .dark-mode .grid-cell-box { background: #0f172a; border-color: #475569; }
        .grid-cell-box.highlighted { background: #bfdbfe; border-color: #2563eb; }
        .btn-custom-table { width: 100%; background: #f1f5f9; border: 1px solid #cbd5e1; padding: 6px; border-radius: 6px; font-size: 11px; font-weight: 600; cursor: pointer; text-align: center; transition: all 0.15s; }
        .btn-custom-table:hover { background: #e2e8f0; border-color: #94a3b8; }
        .dark-mode .btn-custom-table { background: #334155; border-color: #475569; color: #f8fafc; }

        /* Menu de Contexto da Tabela */
        .table-context-menu {
            position: fixed;
            background: #ffffff;
            border: 1px solid #cbd5e1;
            border-radius: 10px;
            box-shadow: 0 12px 35px rgba(0, 0, 0, 0.25);
            padding: 6px 0;
            z-index: 1100;
            width: 230px;
            font-size: 12px;
            animation: fadeInDown 0.15s ease-out;
        }
        .dark-mode .table-context-menu { background: #1e293b; border-color: #334155; color: #f8fafc; }
        .menu-section-title { font-size: 10px; font-weight: 800; text-transform: uppercase; color: #64748b; padding: 6px 14px 4px 14px; letter-spacing: 0.5px; }
        .menu-item { display: flex; align-items: center; gap: 10px; padding: 7px 14px; cursor: pointer; transition: background 0.12s; font-weight: 500; }
        .menu-item:hover { background: #f1f5f9; }
        .dark-mode .menu-item:hover { background: #334155; }
        .menu-item i { width: 16px; text-align: center; }
        .menu-divider { height: 1px; background: #e2e8f0; margin: 4px 0; }
        .dark-mode .menu-divider { background: #334155; }
        .menu-item-color-picker { padding: 6px 14px; }
        .color-swatches { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }
        .swatch-btn { width: 20px; height: 20px; border-radius: 4px; border: 1px solid #cbd5e1; cursor: pointer; transition: transform 0.1s; }
        .swatch-btn:hover { transform: scale(1.2); }

        /* Gestão e Redimensionamento de Imagens */
        .word-image-wrapper {
            position: relative;
            display: inline-block;
            user-select: none;
            max-width: 100%;
            vertical-align: middle;
            transition: outline 0.15s;
        }
        .word-image-wrapper.is-selected {
            outline: 2px solid #2563eb;
        }
        .word-image-wrapper img {
            display: block;
            max-width: 100%;
            border-radius: 2px;
        }
        /* 8 Alças de Redimensionamento */
        .resize-handle {
            position: absolute;
            width: 9px;
            height: 9px;
            background: #ffffff;
            border: 2px solid #2563eb;
            border-radius: 50%;
            display: none;
            z-index: 50;
        }
        .word-image-wrapper.is-selected .resize-handle {
            display: block;
        }
        .handle-nw { top: -5px; left: -5px; cursor: nw-resize; }
        .handle-ne { top: -5px; right: -5px; cursor: ne-resize; }
        .handle-sw { bottom: -5px; left: -5px; cursor: sw-resize; }
        .handle-se { bottom: -5px; right: -5px; cursor: se-resize; }
        .handle-n  { top: -5px; left: calc(50% - 4px); cursor: n-resize; }
        .handle-s  { bottom: -5px; left: calc(50% - 4px); cursor: s-resize; }
        .handle-w  { top: calc(50% - 4px); left: -5px; cursor: w-resize; }
        .handle-e  { top: calc(50% - 4px); right: -5px; cursor: e-resize; }

        /* Botão de Layout Options (Arco clássico do Word) */
        .img-layout-btn {
            position: absolute;
            top: -12px;
            right: -12px;
            width: 26px;
            height: 26px;
            background: #ffffff;
            border: 1.5px solid #2563eb;
            color: #2563eb;
            border-radius: 6px;
            display: none;
            align-items: center;
            justify-content: center;
            font-size: 11px;
            box-shadow: 0 4px 12px rgba(37, 99, 235, 0.3);
            cursor: pointer;
            z-index: 60;
            transition: all 0.15s;
        }
        .img-layout-btn:hover { background: #2563eb; color: #ffffff; }
        .word-image-wrapper.is-selected .img-layout-btn { display: flex; }

        /* Popover de Opções de Layout de Imagem */
        .img-layout-popover {
            position: absolute;
            background: #ffffff;
            border: 1px solid #cbd5e1;
            border-radius: 10px;
            box-shadow: 0 12px 35px rgba(0, 0, 0, 0.25);
            padding: 10px;
            z-index: 1060;
            width: 210px;
            animation: fadeInDown 0.15s ease-out;
        }
        .dark-mode .img-layout-popover { background: #1e293b; border-color: #334155; color: #f8fafc; }
        .popover-title { font-size: 10px; font-weight: 800; text-transform: uppercase; color: #185abd; margin-bottom: 8px; }
        .dark-mode .popover-title { color: #60a5fa; }
        .wrap-modes-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; margin-bottom: 8px; }
        .wrap-mode-btn { background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px 4px; display: flex; flex-direction: column; align-items: center; gap: 4px; font-size: 9.5px; font-weight: 600; cursor: pointer; transition: all 0.15s; text-align: center; }
        .wrap-mode-btn:hover { background: #e0f2fe; border-color: #2563eb; }
        .dark-mode .wrap-mode-btn { background: #334155; border-color: #475569; color: #f8fafc; }
        .wrap-icon { font-size: 14px; }
        .popover-actions { border-top: 1px solid #e2e8f0; padding-top: 6px; }
        .dark-mode .popover-actions { border-color: #334155; }
        .btn-align-quick { background: #f1f5f9; border: 1px solid #cbd5e1; border-radius: 4px; padding: 3px 8px; font-size: 11px; cursor: pointer; }
        .dark-mode .btn-align-quick { background: #334155; border-color: #475569; color: #f8fafc; }
        .btn-del-img { background: #fee2e2; border: 1px solid #fca5a5; border-radius: 4px; padding: 3px 8px; font-size: 11px; cursor: pointer; }

        /* Modos de Quebra de Texto (Text Wrap Classes) */
        .wrap-inline { display: inline-block; vertical-align: baseline; margin: 8px 12px; float: none; clear: none; position: relative; }
        .wrap-square { float: left; margin: 10px 18px 10px 0; shape-outside: margin-box; clear: none; position: relative; }
        .wrap-square-right { float: right; margin: 10px 0 10px 18px; shape-outside: margin-box; clear: none; position: relative; }
        .wrap-behind { position: relative; z-index: 0; opacity: 0.85; margin: 12px auto; float: none; display: block; }
        .wrap-front { position: relative; z-index: 15; margin: 12px auto; float: none; display: block; }

        /* Indicador de Drag Over na Página */
        .word-page.drag-over-page {
            outline: 3px dashed #2563eb !important;
            outline-offset: -3px;
            box-shadow: 0 0 30px rgba(37, 99, 235, 0.35) !important;
        }

        /* Pincel de Formatação */
        body.format-painter-active, body.format-painter-active * {
            cursor: crosshair !important;
        }
        .active-painter {
            background: #fef3c7 !important;
            border-color: #d97706 !important;
            color: #b45309 !important;
            box-shadow: 0 0 0 2px rgba(217, 119, 6, 0.25) !important;
        }

        /* Diálogo Flutuante de Localizar e Substituir (Ctrl+H / Ctrl+F) */
        .find-replace-dialog {
            position: fixed;
            top: 140px;
            right: 40px;
            background: #ffffff;
            border: 1px solid #cbd5e1;
            border-radius: 12px;
            box-shadow: 0 16px 40px rgba(0, 0, 0, 0.22);
            width: 380px;
            z-index: 1080;
            overflow: hidden;
            font-size: 13px;
            animation: fadeInDown 0.15s ease-out;
        }
        .dark-mode .find-replace-dialog { background: #1e293b; border-color: #334155; color: #f8fafc; }
        .fr-header { background: #f8fafc; border-bottom: 1px solid #e2e8f0; display: flex; align-items: center; justify-content: space-between; padding: 6px 12px; }
        .dark-mode .fr-header { background: #0f172a; border-color: #334155; }
        .fr-tabs { display: flex; gap: 4px; }
        .fr-tab { padding: 5px 12px; font-size: 12px; font-weight: 600; color: #64748b; background: transparent; border: none; border-radius: 6px; cursor: pointer; transition: all 0.15s; }
        .fr-tab:hover { background: #e2e8f0; color: #1e293b; }
        .fr-tab.active { background: #ffffff; color: #185abd; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }
        .dark-mode .fr-tab.active { background: #334155; color: #60a5fa; }
        .fr-close-btn { background: transparent; border: none; font-size: 13px; color: #94a3b8; cursor: pointer; padding: 4px 8px; border-radius: 4px; }
        .fr-close-btn:hover { background: #fee2e2; color: #ef4444; }
        .fr-body { padding: 14px 16px; display: flex; flex-direction: column; gap: 10px; }
        .fr-field { display: flex; flex-direction: column; gap: 4px; }
        .fr-label { font-size: 11px; font-weight: 700; color: #475569; }
        .dark-mode .fr-label { color: #94a3b8; }
        .fr-input-wrap { display: flex; align-items: center; border: 1px solid #cbd5e1; border-radius: 6px; padding: 4px 10px; background: #ffffff; }
        .dark-mode .fr-input-wrap { background: #0f172a; border-color: #475569; }
        .fr-input-wrap input { flex: 1; border: none; outline: none; background: transparent; font-size: 12.5px; color: inherit; }
        .fr-badge { font-size: 10px; font-weight: 700; color: #185abd; background: #eff6ff; padding: 2px 6px; border-radius: 10px; white-space: nowrap; margin-left: 6px; }
        .dark-mode .fr-badge { background: #1e3a8a; color: #93c5fd; }
        .fr-options { display: flex; flex-direction: column; gap: 6px; margin-top: 4px; }
        .fr-checkbox-label { display: flex; align-items: center; gap: 6px; font-size: 11px; color: #64748b; cursor: pointer; user-select: none; }
        .fr-footer { background: #f8fafc; border-top: 1px solid #e2e8f0; padding: 8px 16px; display: flex; align-items: center; justify-content: space-between; }
        .dark-mode .fr-footer { background: #0f172a; border-color: #334155; }
        .btn-fr-nav { background: #ffffff; border: 1px solid #cbd5e1; border-radius: 6px; width: 28px; height: 28px; display: flex; align-items: center; justify-content: center; font-size: 11px; cursor: pointer; }
        .btn-fr-nav:hover { background: #f1f5f9; border-color: #94a3b8; }
        .dark-mode .btn-fr-nav { background: #1e293b; border-color: #475569; color: #f8fafc; }
        .btn-fr-action { background: #ffffff; border: 1px solid #cbd5e1; padding: 5px 12px; border-radius: 6px; font-size: 11px; font-weight: 600; cursor: pointer; transition: all 0.15s; }
        .btn-fr-action:hover { background: #f1f5f9; border-color: #94a3b8; }
        .dark-mode .btn-fr-action { background: #1e293b; border-color: #475569; color: #f8fafc; }
        .btn-fr-primary { background: #185abd !important; border-color: #185abd !important; color: #ffffff !important; }
        .btn-fr-primary:hover { background: #104a9b !important; }

        /* Destaques de Localização no Documento */
        .find-highlight { background-color: #fef08a; color: #000000; border-radius: 2px; }
        /* Barra Flutuante de Seleção de IA (Floating Pill) */
        .ai-floating-pill {
            position: fixed;
            background: #ffffff;
            border: 1px solid #2563eb;
            border-radius: 30px;
            box-shadow: 0 10px 30px rgba(37, 99, 235, 0.25);
            padding: 4px 10px;
            display: flex;
            align-items: center;
            gap: 6px;
            z-index: 1040;
            animation: fadeInDown 0.15s ease-out;
            user-select: none;
        }
        .dark-mode .ai-floating-pill { background: #1e293b; border-color: #3b82f6; color: #f8fafc; }
        .ai-pill-brand { display: flex; align-items: center; gap: 5px; font-size: 11px; font-weight: 800; color: #185abd; padding: 0 4px; }
        .dark-mode .ai-pill-brand { color: #60a5fa; }
        .ai-pill-divider { width: 1px; height: 16px; background: #cbd5e1; }
        .dark-mode .ai-pill-divider { background: #475569; }
        .ai-pill-btn { background: #f1f5f9; border: 1px solid #cbd5e1; border-radius: 20px; padding: 3px 9px; font-size: 11px; font-weight: 600; cursor: pointer; display: flex; align-items: center; gap: 4px; transition: all 0.12s; color: inherit; }
        .ai-pill-btn:hover { background: #e0f2fe; border-color: #2563eb; color: #185abd; }
        .dark-mode .ai-pill-btn { background: #334155; border-color: #475569; color: #f8fafc; }
        .dark-mode .ai-pill-btn:hover { background: #1e3a8a; border-color: #3b82f6; color: #93c5fd; }
        .ai-pill-dropdown-wrap { position: relative; }
        .ai-tone-mini-menu {
            position: absolute;
            top: 28px;
            left: 0;
            background: #ffffff;
            border: 1px solid #cbd5e1;
            border-radius: 8px;
            box-shadow: 0 8px 24px rgba(0,0,0,0.18);
            width: 170px;
            padding: 4px;
            display: flex;
            flex-direction: column;
            gap: 2px;
            z-index: 1050;
        }
        .dark-mode .ai-tone-mini-menu { background: #1e293b; border-color: #334155; }
        .ai-tone-mini-menu button { text-align: left; padding: 5px 8px; border-radius: 4px; font-size: 11px; font-weight: 500; border: none; background: transparent; cursor: pointer; color: inherit; transition: background 0.12s; }
        .ai-tone-mini-menu button:hover { background: #e0f2fe; color: #185abd; }
        .dark-mode .ai-tone-mini-menu button:hover { background: #334155; }

        /* Modais de IA (Prompt-to-Document e Assistente Editorial) */
        .ai-modal-backdrop { position: fixed; inset: 0; background: rgba(0, 0, 0, 0.6); backdrop-filter: blur(2px); display: flex; align-items: center; justify-content: center; z-index: 1090; padding: 16px; animation: fadeIn 0.15s ease-out; }
        .ai-modal-box { background: #ffffff; border-radius: 16px; box-shadow: 0 25px 60px rgba(0, 0, 0, 0.35); width: 100%; max-width: 580px; overflow: hidden; border: 1px solid #cbd5e1; display: flex; flex-direction: column; }
        .dark-mode .ai-modal-box { background: #1e293b; border-color: #334155; color: #f8fafc; }
        .ai-modal-header { padding: 16px 20px; border-bottom: 1px solid #e2e8f0; display: flex; align-items: center; justify-content: space-between; }
        .dark-mode .ai-modal-header { border-color: #334155; }
        .ai-modal-close { background: transparent; border: none; font-size: 14px; color: #94a3b8; cursor: pointer; padding: 4px 8px; border-radius: 4px; }
        .ai-modal-close:hover { background: #fee2e2; color: #ef4444; }
        .ai-modal-body { padding: 18px 20px; display: flex; flex-direction: column; }
        .ai-textarea { width: 100%; border: 1px solid #cbd5e1; border-radius: 10px; padding: 10px 12px; font-size: 13px; line-height: 1.5; outline: none; transition: border-color 0.15s; background: #ffffff; color: inherit; resize: vertical; }
        .ai-textarea:focus { border-color: #2563eb; box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.15); }
        .dark-mode .ai-textarea { background: #0f172a; border-color: #475569; }
        .ai-chip { background: #f1f5f9; border: 1px solid #cbd5e1; border-radius: 14px; padding: 3px 10px; font-size: 10.5px; font-weight: 600; cursor: pointer; transition: all 0.12s; color: #475569; }
        .ai-chip:hover { background: #e0f2fe; border-color: #2563eb; color: #185abd; }
        .dark-mode .ai-chip { background: #334155; border-color: #475569; color: #cbd5e1; }
        .ai-select { width: 100%; border: 1px solid #cbd5e1; border-radius: 8px; padding: 6px 10px; font-size: 12px; font-weight: 500; outline: none; background: #ffffff; color: inherit; }
        .dark-mode .ai-select { background: #0f172a; border-color: #475569; }
        .ai-modal-footer { padding: 12px 20px; border-top: 1px solid #e2e8f0; display: flex; align-items: center; justify-content: flex-end; gap: 10px; background: #f8fafc; }
        .dark-mode .ai-modal-footer { background: #0f172a; border-color: #334155; }
        .ai-btn-secondary { background: #ffffff; border: 1px solid #cbd5e1; padding: 7px 16px; border-radius: 8px; font-size: 12px; font-weight: 600; cursor: pointer; transition: all 0.15s; color: #475569; }
        .ai-btn-secondary:hover { background: #f1f5f9; }
        .dark-mode .ai-btn-secondary { background: #334155; border-color: #475569; color: #f8fafc; }
        .ai-btn-primary { background: linear-gradient(135deg, #2563eb, #4f46e5); color: #ffffff; border: none; padding: 7px 18px; border-radius: 8px; font-size: 12px; font-weight: 700; cursor: pointer; transition: all 0.15s; box-shadow: 0 4px 14px rgba(37, 99, 235, 0.3); }
        .ai-btn-primary:hover { opacity: 0.95; transform: translateY(-1px); }

        .first-page-no-hf .page-header-zone, .first-page-no-hf .page-number-display { opacity: 0.08; }
        .word-page.page-landscape { width: 1123px !important; min-height: 794px !important; }
        .word-track-ins { background: #dcfce7; color: #166534; text-decoration: underline; text-decoration-color: #16a34a; border-radius: 2px; padding: 0 2px; }
        .word-track-del { background: #fee2e2; color: #991b1b; text-decoration: line-through; border-radius: 2px; padding: 0 2px; }
        .word-comment-mark { background: #fef08a; border-bottom: 2px solid #eab308; padding: 0 2px; cursor: pointer; }
        .word-watermark {
            position: absolute;
            top: 50%; left: 50%;
            transform: translate(-50%, -50%) rotate(-38deg);
            font-size: 64px; font-weight: 800; letter-spacing: 6px;
            color: rgba(100, 116, 139, 0.14);
            pointer-events: none; user-select: none; white-space: nowrap; z-index: 2;
        }

        @media print {
            .title-bar, .ribbon-tabs, .ribbon-content, .ruler, footer, #focusExitBtn, .hf-floating-toolbar, .table-context-menu, .table-insert-dropdown, .img-layout-popover, .img-layout-btn, .resize-handle, .find-replace-dialog, .ai-floating-pill, .ai-modal-backdrop, #wordCommentsSidebar { display: none !important; }
            .first-page-no-hf .page-header-zone, .first-page-no-hf .page-number-display { display: none !important; }
            .word-track-del { display: none !important; }
            .word-track-ins { background: transparent !important; color: inherit !important; text-decoration: none !important; }
            .word-comment-mark { background: transparent !important; border: none !important; }
            body { background: white !important; }
            .pages-container { gap: 0 !important; padding: 0 !important; }
            .word-page { box-shadow: none !important; margin: 0 !important; page-break-after: always; }
        }

        html:not([data-office-lang="en"]) [data-lang="en"],
        html[data-office-lang="en"] [data-lang="pt"] {
            display: none !important;
        }
    </style>
</head>
<body id="wordAppBody">

    <!-- 1. Authentic Word 365 Title Bar -->
    <div class="title-bar">
        <a href="../index.php" title="Voltar ao OfficeClone" data-i18n-title="backToOffice" class="px-2 py-1 bg-blue-700 hover:bg-blue-800 text-white font-bold rounded flex items-center gap-1 text-xs transition-colors flex-shrink-0">
            <span>←</span> <span class="hidden sm:inline">OfficeClone</span>
        </a>

        <div class="flex items-center gap-1 ml-1 flex-shrink-0">
            <button onclick="saveDocument()" class="tool-btn" title="Salvar (Ctrl+S)" data-i18n-title="saveDoc"><i class="fa-regular fa-floppy-disk text-blue-700"></i></button>
            <button onclick="formatDoc('undo')" class="tool-btn" title="Desfazer (Ctrl+Z)" data-i18n-title="undo"><i class="fa-solid fa-rotate-left"></i></button>
            <button onclick="formatDoc('redo')" class="tool-btn" title="Refazer (Ctrl+Y)" data-i18n-title="redo"><i class="fa-solid fa-rotate-right"></i></button>
            <button onclick="WordPro.openCloudManager()" class="tool-btn text-sky-600" title="OfficeCloud (Nuvem)"><i class="fa-solid fa-cloud"></i></button>
        </div>

        <div class="h-4 w-px bg-gray-300 mx-1 flex-shrink-0"></div>

        <!-- Auto-save Toggle -->
        <div class="hidden md:flex items-center gap-2 text-xs flex-shrink-0">
            <span class="text-gray-500 font-medium" data-i18n="autoSave">Salvamento Automático</span>
            <div id="autoSaveToggle" onclick="toggleAutoSave()" class="w-8 h-4 bg-blue-600 rounded-full relative cursor-pointer transition-all">
                <div class="w-3 h-3 bg-white rounded-full absolute top-0.5 right-0.5 transition-all"></div>
            </div>
        </div>

        <!-- Document Title -->
        <div class="flex items-center gap-1.5 ml-1 font-semibold text-xs text-gray-700 flex-shrink-0">
            <i class="fa-solid fa-file-word text-blue-700 text-sm"></i>
            <input type="text" id="docTitleInput" value="Documento1" onchange="handleTitleChange(this.value)" class="bg-transparent hover:bg-black/5 focus:bg-white px-1.5 py-0.5 rounded border border-transparent focus:border-blue-500 outline-none text-xs font-semibold max-w-[110px]">
            <span id="saveStatusBadge" class="hidden lg:inline text-[11px] text-green-600 font-normal ml-1" data-i18n="saved">Salvo</span>
            <button type="button" onclick="WordRecovery.openModal()" class="hidden md:inline-flex items-center gap-1 text-[11px] px-1.5 py-0.5 rounded border border-slate-300 dark:border-slate-600 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300" title="Recuperar versões locais anteriores" data-i18n-title="btnRecoverTitle">
                <i class="fa-solid fa-clock-rotate-left"></i> <span data-i18n="btnRecover">Recuperar</span>
            </button>
        </div>

        <!-- Center Search Box (enxuto para não empurrar os botões) -->
        <div class="hidden xl:flex flex-1 max-w-xs mx-auto items-center bg-gray-100 dark:bg-gray-800 border border-gray-300 dark:border-gray-700 rounded px-2 py-0.5 gap-2 min-w-0">
            <i class="fa-solid fa-magnifying-glass text-gray-400 text-xs"></i>
            <input type="text" id="quickSearchInput" placeholder="Pesquisar (Ctrl+F)..." data-i18n-ph="searchPlaceholder" onkeydown="if(event.key==='Enter') executeQuickSearch(this.value)" class="bg-transparent border-none outline-none text-xs w-full text-gray-700 dark:text-gray-200">
        </div>

        <!-- Right Quick Tools -->
        <div class="flex items-center gap-1.5 ml-auto flex-shrink-0">
            <button onclick="toggleDarkMode()" class="tool-btn" title="Alternar Modo Escuro/Claro" data-i18n-title="darkModeTitle">
                <i class="fa-solid fa-moon"></i>
            </button>
            <button onclick="toggleFocusMode()" class="hidden md:flex px-2 py-1 bg-purple-600 hover:bg-purple-700 text-white rounded text-xs font-semibold items-center gap-1 shadow-sm">
                <i class="fa-solid fa-bullseye"></i> <span data-i18n="focusMode">Modo Foco</span>
            </button>
            <label class="hidden lg:flex px-2 py-1 bg-amber-600 hover:bg-amber-700 text-white rounded text-xs font-semibold items-center gap-1 cursor-pointer shadow-sm" title="Abrir Documento (.docx, .doc, .odt, .rtf, .txt, .pdf, .html, .pages...)">
                <i class="fa-solid fa-folder-open"></i> <span data-i18n="openDocx">Abrir Documento</span>
                <input type="file" id="wordFileInput" accept=".docx,.doc,.docm,.dot,.dotx,.odt,.ott,.fodt,.rtf,.txt,.html,.htm,.md,.wps,.wpd,.pages,.pdf" class="hidden" onchange="uploadWordDocument(event)">
            </label>
            <button onclick="downloadAsDocx()" class="hidden sm:flex px-2.5 py-1 bg-blue-700 hover:bg-blue-800 text-white rounded text-xs font-bold items-center gap-1 shadow-sm" title="Baixar Documento no padrão Word (.docx)">
                <i class="fa-solid fa-download"></i> <span data-i18n="downloadDocx">Baixar .DOCX</span>
            </button>

            <!-- Seletor Bilíngue [🇧🇷 PT] [🇺🇸 EN] -->
            <div class="flex items-center gap-0.5 bg-gray-200 dark:bg-gray-800 p-0.5 rounded-lg border border-gray-300 dark:border-gray-700 flex-shrink-0">
                <button id="wordLangBtnPt" onclick="setWordLanguage('pt')" class="px-2 py-0.5 rounded text-[10.5px] font-bold transition-all cursor-pointer">🇧🇷 PT</button>
                <button id="wordLangBtnEn" onclick="setWordLanguage('en')" class="px-2 py-0.5 rounded text-[10.5px] font-bold transition-all cursor-pointer">🇺🇸 EN</button>
            </div>

            <!-- Google OAuth & 4U Credits Container (DESTAQUE PERMANENTE) -->
            <div id="googleAuthContainer" class="flex items-center ml-1 flex-shrink-0"></div>
        </div>
    </div>

    <!-- 2. Authentic Ribbon Tabs -->
    <div class="ribbon-tabs">
        <button class="ribbon-tab file-btn" onclick="openFileDrawer()"><i class="fa-solid fa-bars mr-1"></i> <span data-i18n="tabFile">Arquivo</span></button>
        <button class="ribbon-tab active" data-tab="home" onclick="switchRibbonTab('home')"><span data-i18n="tabHome">Página Inicial</span></button>
        <button class="ribbon-tab" data-tab="insert" onclick="switchRibbonTab('insert')"><span data-i18n="tabInsert">Inserir</span></button>
        <button class="ribbon-tab" data-tab="layout" onclick="switchRibbonTab('layout')"><span data-i18n="tabLayout">Layout</span></button>
        <button class="ribbon-tab" data-tab="references" onclick="switchRibbonTab('references')"><span data-i18n="tabReferences">Referências</span></button>
        <button class="ribbon-tab" data-tab="review" onclick="switchRibbonTab('review')"><span data-i18n="tabReview">Revisão</span></button>
        <button class="ribbon-tab" data-tab="view" onclick="switchRibbonTab('view')"><span data-i18n="tabView">Exibir</span></button>
    </div>

    <!-- 3. Ribbon Content Toolbars -->
    <div class="ribbon-content">
        
        <!-- TAB: PÁGINA INICIAL -->
        <div id="tab-home" class="flex items-center gap-2 h-full">
            
            <!-- Clipboard -->
            <div class="ribbon-group">
                <div class="ribbon-group-content">
                    <button onmousedown="event.preventDefault()" onclick="pasteFromClipboard()" class="tool-btn-lg" title="Colar (Ctrl+V)" data-i18n-title="pasteTitle"><i class="fa-solid fa-paste text-blue-700 text-lg"></i><span data-i18n="paste">Colar</span></button>
                    <div class="flex flex-col gap-0.5">
                        <button onmousedown="event.preventDefault()" onclick="formatDoc('cut')" class="tool-btn" title="Recortar (Ctrl+X)" data-i18n-title="cutTitle"><i class="fa-solid fa-scissors"></i></button>
                        <button onmousedown="event.preventDefault()" onclick="formatDoc('copy')" class="tool-btn" title="Copiar (Ctrl+C)" data-i18n-title="copyTitle"><i class="fa-solid fa-copy"></i></button>
                    </div>
                    <button id="btnFormatPainter" onclick="WordTypography.toggleFormatPainter(false)" ondblclick="WordTypography.toggleFormatPainter(true)" class="tool-btn-lg" title="Pincel de Formatação (Clique 1x para aplicar, 2x para fixar)" data-i18n-title="painterTitle"><i class="fa-solid fa-paintbrush text-amber-600 text-base"></i><span data-i18n="painter">Pincel</span></button>
                </div>
                <span class="ribbon-group-label" data-i18n="grpClipboard">Área de Transf.</span>
            </div>

            <!-- Font -->
            <div class="ribbon-group">
                <div class="ribbon-group-content flex-col justify-center gap-1">
                    <div class="flex items-center gap-1.5">
                        <select onchange="formatDoc('fontName', this.value)" class="text-xs border border-gray-300 dark:border-gray-600 rounded px-2 py-0.5 bg-transparent outline-none w-32 font-medium">
                            <option value="Segoe UI">Segoe UI</option>
                            <option value="Calibri">Calibri</option>
                            <option value="Arial">Arial</option>
                            <option value="Times New Roman">Times New Roman</option>
                            <option value="Lora">Lora (Serif)</option>
                            <option value="Georgia">Georgia</option>
                            <option value="JetBrains Mono">JetBrains Mono</option>
                            <option value="Impact">Impact</option>
                        </select>
                        <select onchange="formatDoc('fontSize', this.value)" class="text-xs border border-gray-300 dark:border-gray-600 rounded px-1.5 py-0.5 bg-transparent outline-none w-14 font-medium">
                            <option value="1">8pt</option>
                            <option value="2">10pt</option>
                            <option value="3" selected>12pt</option>
                            <option value="4">14pt</option>
                            <option value="5">18pt</option>
                            <option value="6">24pt</option>
                            <option value="7">36pt</option>
                        </select>
                        <button onmousedown="event.preventDefault()" onclick="changeFontSize(1)" class="tool-btn" title="Aumentar Fonte" data-i18n-title="increaseFontTitle"><i class="fa-solid fa-arrow-up-a-z"></i></button>
                        <button onmousedown="event.preventDefault()" onclick="changeFontSize(-1)" class="tool-btn" title="Diminuir Fonte" data-i18n-title="decreaseFontTitle"><i class="fa-solid fa-arrow-down-z-a"></i></button>
                        <button onmousedown="event.preventDefault()" onclick="formatDoc('removeFormat')" class="tool-btn" title="Limpar Formatação" data-i18n-title="clearFormatTitle"><i class="fa-solid fa-eraser text-red-500"></i></button>
                    </div>
                    <div class="flex items-center gap-1">
                        <button onmousedown="event.preventDefault()" onclick="formatDoc('bold')" class="tool-btn font-bold" title="Negrito (Ctrl+B)" data-i18n-title="boldTitle"><b>B</b></button>
                        <button onmousedown="event.preventDefault()" onclick="formatDoc('italic')" class="tool-btn italic" title="Itálico (Ctrl+I)" data-i18n-title="italicTitle"><i>I</i></button>
                        <button onmousedown="event.preventDefault()" onclick="formatDoc('underline')" class="tool-btn underline" title="Sublinhado (Ctrl+U)" data-i18n-title="underlineTitle"><u>U</u></button>
                        <button onmousedown="event.preventDefault()" onclick="formatDoc('strikeThrough')" class="tool-btn line-through" title="Tachado" data-i18n-title="strikeTitle"><s>S</s></button>
                        <button onmousedown="event.preventDefault()" onclick="formatDoc('subscript')" class="tool-btn" title="Subscrito" data-i18n-title="subscriptTitle">X₂</button>
                        <button onmousedown="event.preventDefault()" onclick="formatDoc('superscript')" class="tool-btn" title="Sobrescrito" data-i18n-title="superscriptTitle">X²</button>
                        <div class="h-4 w-px bg-gray-300 mx-0.5"></div>

                        <!-- Split Button Cor da Fonte -->
                        <div class="color-split-btn relative inline-flex items-center" id="fontColorSplitWrap">
                            <button type="button" class="tool-btn-split-main" onmousedown="event.preventDefault()" onclick="applyFontColor(currentFontColor)" title="Cor da Fonte" data-i18n-title="fontColorTitle">
                                <span class="font-color-icon-wrap">
                                    <span class="font-color-letter">A</span>
                                    <span id="fontColorBar" class="font-color-stripe" style="background-color: #dc2626;"></span>
                                </span>
                            </button>
                            <button type="button" class="tool-btn-split-arrow" onmousedown="event.preventDefault()" onclick="toggleColorDropdown('fontColorDropdown')" title="Mais cores de fonte">
                                <i class="fa-solid fa-chevron-down"></i>
                            </button>
                            <!-- Dropdown de Cores de Fonte -->
                            <div id="fontColorDropdown" class="word-color-dropdown hidden" onclick="event.stopPropagation()">
                                <div class="color-palette-title" data-i18n="fontColorPaletteTitle">Cores Padrão</div>
                                <div class="color-grid">
                                    <button type="button" class="color-chip" style="background:#000000;" title="Preto" onmousedown="event.preventDefault()" onclick="applyFontColor('#000000')"></button>
                                    <button type="button" class="color-chip" style="background:#475569;" title="Cinza Escuro" onmousedown="event.preventDefault()" onclick="applyFontColor('#475569')"></button>
                                    <button type="button" class="color-chip" style="background:#94a3b8;" title="Cinza Médio" onmousedown="event.preventDefault()" onclick="applyFontColor('#94a3b8')"></button>
                                    <button type="button" class="color-chip" style="background:#ffffff; border:1px solid #cbd5e1;" title="Branco" onmousedown="event.preventDefault()" onclick="applyFontColor('#ffffff')"></button>
                                    <button type="button" class="color-chip" style="background:#dc2626;" title="Vermelho" onmousedown="event.preventDefault()" onclick="applyFontColor('#dc2626')"></button>
                                    <button type="button" class="color-chip" style="background:#ea580c;" title="Laranja" onmousedown="event.preventDefault()" onclick="applyFontColor('#ea580c')"></button>
                                    <button type="button" class="color-chip" style="background:#ca8a04;" title="Dourado / Amarelo" onmousedown="event.preventDefault()" onclick="applyFontColor('#ca8a04')"></button>
                                    <button type="button" class="color-chip" style="background:#16a34a;" title="Verde" onmousedown="event.preventDefault()" onclick="applyFontColor('#16a34a')"></button>
                                    <button type="button" class="color-chip" style="background:#0284c7;" title="Azul Claro" onmousedown="event.preventDefault()" onclick="applyFontColor('#0284c7')"></button>
                                    <button type="button" class="color-chip" style="background:#2563eb;" title="Azul Word" onmousedown="event.preventDefault()" onclick="applyFontColor('#2563eb')"></button>
                                    <button type="button" class="color-chip" style="background:#7c3aed;" title="Roxo" onmousedown="event.preventDefault()" onclick="applyFontColor('#7c3aed')"></button>
                                    <button type="button" class="color-chip" style="background:#db2777;" title="Rosa" onmousedown="event.preventDefault()" onclick="applyFontColor('#db2777')"></button>
                                    <button type="button" class="color-chip" style="background:#7f1d1d;" title="Bordô" onmousedown="event.preventDefault()" onclick="applyFontColor('#7f1d1d')"></button>
                                    <button type="button" class="color-chip" style="background:#9a3412;" title="Ferrugem" onmousedown="event.preventDefault()" onclick="applyFontColor('#9a3412')"></button>
                                    <button type="button" class="color-chip" style="background:#14532d;" title="Verde Escuro" onmousedown="event.preventDefault()" onclick="applyFontColor('#14532d')"></button>
                                    <button type="button" class="color-chip" style="background:#0c4a6e;" title="Azul Marinho" onmousedown="event.preventDefault()" onclick="applyFontColor('#0c4a6e')"></button>
                                    <button type="button" class="color-chip" style="background:#1e1b4b;" title="Índigo Escuro" onmousedown="event.preventDefault()" onclick="applyFontColor('#1e1b4b')"></button>
                                    <button type="button" class="color-chip" style="background:#581c87;" title="Púrpura Escuro" onmousedown="event.preventDefault()" onclick="applyFontColor('#581c87')"></button>
                                </div>
                                <div class="border-t border-gray-200 dark:border-gray-700 pt-2 mt-1">
                                    <label class="flex items-center gap-2 px-1.5 py-1 text-xs cursor-pointer hover:bg-gray-100 dark:hover:bg-slate-700 rounded transition-colors" onmousedown="saveWordSelection()">
                                        <i class="fa-solid fa-palette text-blue-600"></i>
                                        <span class="font-medium" data-i18n="moreColors">Mais Cores...</span>
                                        <input type="color" value="#dc2626" onchange="applyFontColor(this.value)" class="hidden">
                                    </label>
                                </div>
                            </div>
                        </div>

                        <!-- Split Button Cor de Realce -->
                        <div class="color-split-btn relative inline-flex items-center" id="hiliteColorSplitWrap">
                            <button type="button" class="tool-btn-split-main" onmousedown="event.preventDefault()" onclick="applyHiliteColor(currentHiliteColor)" title="Cor de Realce" data-i18n-title="highlightColorTitle">
                                <span class="font-color-icon-wrap">
                                    <i class="fa-solid fa-highlighter text-xs text-gray-700 dark:text-gray-200"></i>
                                    <span id="hiliteColorBar" class="font-color-stripe" style="background-color: #facc15;"></span>
                                </span>
                            </button>
                            <button type="button" class="tool-btn-split-arrow" onmousedown="event.preventDefault()" onclick="toggleColorDropdown('hiliteColorDropdown')" title="Cores de realce">
                                <i class="fa-solid fa-chevron-down"></i>
                            </button>
                            <!-- Dropdown de Cores de Realce -->
                            <div id="hiliteColorDropdown" class="word-color-dropdown hidden" onclick="event.stopPropagation()">
                                <div class="color-palette-title" data-i18n="hilitePaletteTitle">Cores de Realce</div>
                                <div class="color-grid">
                                    <button type="button" class="color-chip" style="background:#ffff00;" title="Amarelo" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#ffff00')"></button>
                                    <button type="button" class="color-chip" style="background:#22c55e;" title="Verde Claro" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#22c55e')"></button>
                                    <button type="button" class="color-chip" style="background:#06b6d4;" title="Ciano" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#06b6d4')"></button>
                                    <button type="button" class="color-chip" style="background:#ec4899;" title="Rosa" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#ec4899')"></button>
                                    <button type="button" class="color-chip" style="background:#3b82f6;" title="Azul" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#3b82f6')"></button>
                                    <button type="button" class="color-chip" style="background:#ef4444;" title="Vermelho" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#ef4444')"></button>
                                    <button type="button" class="color-chip" style="background:#1e3a8a;" title="Azul Escuro" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#1e3a8a')"></button>
                                    <button type="button" class="color-chip" style="background:#0d9488;" title="Azul-petróleo" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#0d9488')"></button>
                                    <button type="button" class="color-chip" style="background:#15803d;" title="Verde Escuro" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#15803d')"></button>
                                    <button type="button" class="color-chip" style="background:#7e22ce;" title="Roxo" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#7e22ce')"></button>
                                    <button type="button" class="color-chip" style="background:#b91c1c;" title="Vinho" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#b91c1c')"></button>
                                    <button type="button" class="color-chip" style="background:#64748b;" title="Cinza" onmousedown="event.preventDefault()" onclick="applyHiliteColor('#64748b')"></button>
                                </div>
                                <div class="border-t border-gray-200 dark:border-gray-700 pt-2 mt-1">
                                    <button type="button" class="flex items-center gap-2 w-full px-1.5 py-1 text-xs text-left cursor-pointer hover:bg-gray-100 dark:hover:bg-slate-700 rounded transition-colors font-medium text-gray-700 dark:text-gray-300" onmousedown="event.preventDefault()" onclick="applyHiliteColor('transparent')">
                                        <i class="fa-solid fa-ban text-red-500"></i>
                                        <span data-i18n="noHighlight">Sem Cores (Remover)</span>
                                    </button>
                                </div>
                            </div>
                        </div>
                    </div>
                </div>
                <span class="ribbon-group-label" data-i18n="grpFont">Fonte</span>
            </div>

            <!-- Paragraph -->
            <div class="ribbon-group">
                <div class="ribbon-group-content flex-col justify-center gap-1">
                    <div class="flex items-center gap-1">
                        <button id="btnList_ul" onmousedown="event.preventDefault()" onclick="formatDoc('insertUnorderedList')" class="tool-btn" title="Lista com Marcadores" data-i18n-title="bulletListTitle"><i class="fa-solid fa-list-ul"></i></button>
                        <button id="btnList_ol" onmousedown="event.preventDefault()" onclick="formatDoc('insertOrderedList')" class="tool-btn" title="Lista Numerada" data-i18n-title="numberListTitle"><i class="fa-solid fa-list-ol"></i></button>
                        <button onmousedown="event.preventDefault()" onclick="formatDoc('outdent')" class="tool-btn" title="Diminuir Recuo" data-i18n-title="outdentTitle"><i class="fa-solid fa-outdent"></i></button>
                        <button onmousedown="event.preventDefault()" onclick="formatDoc('indent')" class="tool-btn" title="Aumentar Recuo" data-i18n-title="indentTitle"><i class="fa-solid fa-indent"></i></button>
                        <div class="h-4 w-px bg-gray-300 mx-0.5"></div>
                        <!-- Espaçamento entre linhas -->
                        <div class="flex items-center gap-1" title="Espaçamento entre Linhas" data-i18n-title="lineSpacingTitle">
                            <i class="fa-solid fa-arrows-up-down text-gray-500 text-[10px]"></i>
                            <select onchange="WordTypography.setLineSpacing(this.value)" class="text-xs border border-gray-300 dark:border-gray-600 rounded px-1 py-0.5 bg-transparent outline-none w-[72px] font-medium" title="Espaçamento entre Linhas (ABNT 1.5)">
                                <option value="1.0">1.0</option>
                                <option value="1.15">1.15</option>
                                <option value="1.5" selected>1.5 ABNT</option>
                                <option value="2.0">2.0 Duplo</option>
                            </select>
                        </div>
                    </div>
                    <div class="flex items-center gap-1">
                        <button id="btnAlign_left" onmousedown="event.preventDefault()" onclick="WordTypography.setAlignment('left')" class="tool-btn" title="Alinhar à Esquerda (Ctrl+L)" data-i18n-title="alignLeftTitle"><i class="fa-solid fa-align-left"></i></button>
                        <button id="btnAlign_center" onmousedown="event.preventDefault()" onclick="WordTypography.setAlignment('center')" class="tool-btn" title="Centralizar (Ctrl+E)" data-i18n-title="alignCenterTitle"><i class="fa-solid fa-align-center"></i></button>
                        <button id="btnAlign_right" onmousedown="event.preventDefault()" onclick="WordTypography.setAlignment('right')" class="tool-btn" title="Alinhar à Direita (Ctrl+R)" data-i18n-title="alignRightTitle"><i class="fa-solid fa-align-right"></i></button>
                        <button id="btnAlign_justify" onmousedown="event.preventDefault()" onclick="WordTypography.setAlignment('justify')" class="tool-btn" title="Justificado Real ABNT (Ctrl+J)" data-i18n-title="alignJustifyTitle"><i class="fa-solid fa-align-justify"></i></button>
                    </div>
                </div>
                <span class="ribbon-group-label" data-i18n="grpParagraph">Parágrafo</span>
            </div>

            <!-- Styles Gallery -->
            <div class="ribbon-group">
                <div class="ribbon-group-content gap-1.5">
                    <button id="btnStyle_p" onmousedown="event.preventDefault()" onclick="formatDoc('formatBlock', 'p')" class="style-card active">
                        <div class="text-xs font-semibold" data-i18n="styleNormal">Normal</div>
                        <div class="text-[9px] text-gray-400">AaBbCc</div>
                    </button>
                    <button id="btnStyle_h1" onmousedown="event.preventDefault()" onclick="formatDoc('formatBlock', 'h1')" class="style-card">
                        <div class="text-xs font-bold text-blue-700 dark:text-blue-400" data-i18n="styleH1">Título 1</div>
                        <div class="text-[9px] text-gray-400">AaBbCc</div>
                    </button>
                    <button id="btnStyle_h2" onmousedown="event.preventDefault()" onclick="formatDoc('formatBlock', 'h2')" class="style-card">
                        <div class="text-xs font-semibold text-blue-600 dark:text-blue-300" data-i18n="styleH2">Título 2</div>
                        <div class="text-[9px] text-gray-400">AaBbCc</div>
                    </button>
                    <button id="btnStyle_blockquote" onmousedown="event.preventDefault()" onclick="formatDoc('formatBlock', 'blockquote')" class="style-card">
                        <div class="text-xs italic text-gray-600 dark:text-gray-300" data-i18n="styleQuote">Citação</div>
                        <div class="text-[9px] text-gray-400">AaBbCc</div>
                    </button>
                </div>
                <span class="ribbon-group-label" data-i18n="grpStyles">Estilos Rápidos</span>
            </div>

            <!-- Editing -->
            <div class="ribbon-group">
                <div class="ribbon-group-content flex-col justify-center gap-1">
                    <button onclick="WordTypography.openFindModal()" class="flex items-center gap-1.5 px-2 py-0.5 hover:bg-gray-100 dark:hover:bg-gray-700 rounded text-xs text-gray-700 dark:text-gray-300 w-full text-left" title="Localizar no Documento (Ctrl+F)" data-i18n-title="findTitle">
                        <i class="fa-solid fa-magnifying-glass text-blue-600"></i> <span data-i18n="find">Localizar</span>
                    </button>
                    <button onclick="WordTypography.openReplaceModal()" class="flex items-center gap-1.5 px-2 py-0.5 hover:bg-gray-100 dark:hover:bg-gray-700 rounded text-xs text-gray-700 dark:text-gray-300 w-full text-left" title="Localizar e Substituir (Ctrl+H)" data-i18n-title="replaceTitle">
                        <i class="fa-solid fa-arrow-right-arrow-left text-green-600"></i> <span data-i18n="replace">Substituir</span>
                    </button>
                </div>
                <span class="ribbon-group-label" data-i18n="grpEditing">Edição</span>
            </div>
        </div>

        <!-- TAB: INSERIR -->
        <div id="tab-insert" class="hidden items-center gap-2 h-full">
            <div class="ribbon-group">
                <div class="ribbon-group-content gap-2">
                    <button onclick="WordAiAssistant.openPromptModal()" class="tool-btn-lg bg-blue-50/50 dark:bg-blue-950/20 text-blue-700 dark:text-blue-300 font-bold border border-blue-200 dark:border-blue-800" title="Gerar Minuta ou Documento com IA" data-i18n-title="generateAiTitle"><i class="fa-solid fa-wand-magic-sparkles text-blue-600 text-lg"></i><span data-i18n="generateAi">Gerar c/ IA</span></button>
                    <button id="btnInsertTableRibbon" onclick="WordTableManager.toggleInsertDropdown(this)" class="tool-btn-lg" title="Inserir Tabela Dinâmica com Grade" data-i18n-title="tableTitle"><i class="fa-solid fa-table text-blue-600 text-lg"></i><span data-i18n="table">Tabela ▼</span></button>
                    <label class="tool-btn-lg cursor-pointer">
                        <i class="fa-regular fa-image text-green-600 text-lg"></i><span data-i18n="image">Imagem</span>
                        <input type="file" accept="image/*" class="hidden" onchange="insertImageFile(event)">
                    </label>
                    <button onclick="insertHorizontalRule()" class="tool-btn-lg"><i class="fa-solid fa-minus text-gray-600 text-lg"></i><span data-i18n="line">Linha</span></button>
                    <button onclick="WordPaginator.insertPageBreak()" class="tool-btn-lg" title="Quebra de Página A4 (Ctrl+Enter)" data-i18n-title="pageBreakTitle"><i class="fa-solid fa-file-circle-plus text-purple-600 text-lg"></i><span data-i18n="pageBreak">Quebra Pág.</span></button>
                    <button onclick="WordPaginator.enterHeaderFooterMode('header')" class="tool-btn-lg" title="Editar Cabeçalho (ou duplo clique no topo da página)" data-i18n-title="headerTitle"><i class="fa-solid fa-heading text-blue-600 text-lg"></i><span data-i18n="header">Cabeçalho</span></button>
                    <button onclick="WordPaginator.enterHeaderFooterMode('footer')" class="tool-btn-lg" title="Editar Rodapé (ou duplo clique na base da página)" data-i18n-title="footerTitle"><i class="fa-solid fa-shoe-prints text-blue-600 text-lg"></i><span data-i18n="footer">Rodapé</span></button>
                    <button onclick="insertLinkPrompt()" class="tool-btn-lg"><i class="fa-solid fa-link text-blue-500 text-lg"></i><span data-i18n="link">Link</span></button>
                    <button onclick="WordPro.insertTextBox()" class="tool-btn-lg" title="Caixa de Texto Flutuante"><i class="fa-solid fa-square-pen text-indigo-600 text-lg"></i><span>Caixa Texto</span></button>
                    <button onclick="WordPro.openShapesModal()" class="tool-btn-lg" title="Formas SVG"><i class="fa-solid fa-shapes text-orange-600 text-lg"></i><span>Formas</span></button>
                    <button onclick="WordPro.openEquationModal()" class="tool-btn-lg" title="Inserir Equação"><i class="fa-solid fa-square-root-variable text-purple-600 text-lg"></i><span>Equação</span></button>
                    <button onclick="WordPro.openMailMergeModal()" class="tool-btn-lg" title="Mala Direta (CSV)"><i class="fa-solid fa-envelope-open-text text-emerald-600 text-lg"></i><span>Mala Direta</span></button>
                </div>
                <span class="ribbon-group-label" data-i18n="grpElements">Elementos</span>
            </div>
        </div>

        <!-- TAB: LAYOUT -->
        <div id="tab-layout" class="hidden items-center gap-2 h-full">
            <div class="ribbon-group">
                <div class="ribbon-group-content gap-2">
                    <button onclick="WordPaginator.applyMargins('abnt')" class="tool-btn-lg active" title="Margens ABNT: Superior 3cm, Esquerda 3cm, Direita 2cm, Inferior 2cm" data-i18n-title="marginsAbntTitle"><i class="fa-solid fa-graduation-cap text-lg text-blue-600"></i><span data-i18n="marginsAbnt">Margens ABNT</span></button>
                    <button onclick="WordPaginator.applyMargins('normal')" class="tool-btn-lg" title="Margens Normais Office (2,54 cm)" data-i18n-title="marginsNormalTitle"><i class="fa-solid fa-table-columns text-lg"></i><span data-i18n="marginsNormal">Margem Padrão</span></button>
                    <button onclick="WordPaginator.applyMargins('narrow')" class="tool-btn-lg" title="Margens Estreitas (1,27 cm)" data-i18n-title="marginsNarrowTitle"><i class="fa-solid fa-arrows-left-right text-lg"></i><span data-i18n="marginsNarrow">Margem Estreita</span></button>
                    <button onclick="setPageOrientation('portrait')" class="tool-btn-lg active"><i class="fa-solid fa-file text-lg"></i><span data-i18n="portrait">Retrato</span></button>
                    <button onclick="setPageOrientation('landscape')" class="tool-btn-lg"><i class="fa-solid fa-file-invoice text-lg"></i><span data-i18n="landscape">Paisagem</span></button>
                    <button id="btnAbntFirstPage" onclick="WordPro.toggleDifferentFirstPage()" class="tool-btn-lg" title="Ocultar cabeçalho e nº da 1ª página (Capa/ABNT)"><i class="fa-solid fa-file-shield text-indigo-600 text-lg"></i><span>1ª Pág. ABNT</span></button>
                    <button onclick="WordPro.toggleActivePageLandscape()" class="tool-btn-lg" title="Alternar Paisagem só na página ativa"><i class="fa-solid fa-rotate text-amber-600 text-lg"></i><span>Seção Paisagem</span></button>
                    <select onchange="WordPro.setColumns(this.value)" class="text-xs border rounded px-1.5 py-1 bg-transparent cursor-pointer" title="Colunas">
                        <option value="1">1 Coluna</option>
                        <option value="2">2 Colunas</option>
                        <option value="3">3 Colunas</option>
                    </select>
                    <button onclick="WordPro.promptWatermark()" class="tool-btn-lg" title="Marca d'Água"><i class="fa-solid fa-stamp text-gray-600 text-lg"></i><span>Marca d'Água</span></button>
                    <button onclick="WordPro.openPageDesignModal()" class="tool-btn-lg" title="Cor e Borda da Página" data-i18n-title="pageDesignTitle"><i class="fa-solid fa-palette text-pink-600 text-lg"></i><span data-i18n="pageDesign">Cor/Borda</span></button>
                </div>
                <span class="ribbon-group-label" data-i18n="grpPageSetup">Configuração de Página</span>
            </div>
        </div>

        <!-- TAB: REFERÊNCIAS -->
        <div id="tab-references" class="hidden items-center gap-2 h-full">
            <div class="ribbon-group">
                <div class="ribbon-group-content gap-2">
                    <button onclick="WordPro.insertAutoToc()" class="tool-btn-lg" title="Inserir ou Atualizar Sumário Automático" data-i18n-title="autoTocTitle"><i class="fa-solid fa-list-ol text-blue-600 text-lg"></i><span data-i18n="autoToc">Sumário Auto</span></button>
                    <button onclick="WordPro.insertFootnote()" class="tool-btn-lg" title="Inserir Nota de Rodapé" data-i18n-title="footnoteTitle"><i class="fa-solid fa-superscript text-indigo-600 text-lg"></i><span data-i18n="footnote">Nota Rodapé</span></button>
                    <button onclick="WordPro.insertCaption('Figure')" class="tool-btn-lg" title="Legenda de Figura" data-i18n-title="captionFigTitle"><i class="fa-regular fa-image text-emerald-600 text-lg"></i><span data-i18n="captionFig">Legenda Fig.</span></button>
                    <button onclick="WordPro.insertCaption('Table')" class="tool-btn-lg" title="Legenda de Tabela" data-i18n-title="captionTabTitle"><i class="fa-solid fa-table text-amber-600 text-lg"></i><span data-i18n="captionTab">Legenda Tab.</span></button>
                    <button onclick="WordPro.openAbntModal()" class="tool-btn-lg" title="Citações e Referências Bibliográficas ABNT NBR 6023" data-i18n-title="abntTitle"><i class="fa-solid fa-graduation-cap text-purple-600 text-lg"></i><span>ABNT NBR 6023</span></button>
                </div>
                <span class="ribbon-group-label" data-i18n="tabReferences">Referências &amp; ABNT</span>
            </div>
        </div>

        <!-- TAB: REVISÃO -->
        <div id="tab-review" class="hidden items-center gap-2 h-full">
            <div class="ribbon-group">
                <div class="ribbon-group-content gap-2">
                    <button onclick="showWordCountModal()" class="tool-btn-lg"><i class="fa-solid fa-spell-check text-blue-600 text-lg"></i><span data-i18n="wordCount">Contagem</span></button>
                    <button onclick="WordPro.toggleCommentsSidebar()" class="tool-btn-lg" title="Comentários na Margem" data-i18n-title="commentsTitle"><i class="fa-regular fa-comments text-amber-600 text-lg"></i><span data-i18n="commentsBtn">Comentários</span></button>
                    <button id="btnTrackChanges" onclick="WordPro.toggleTrackChanges()" class="tool-btn-lg" title="Controlar Alterações (Inserções/Exclusões)" data-i18n-title="trackChangesTitle"><i class="fa-solid fa-code-compare text-emerald-600 text-lg"></i><span data-i18n="trackChangesBtn">Controlar Alt.</span></button>
                    <button onclick="WordPro.acceptAllChanges()" class="tool-btn-lg" title="Aceitar Todas Alterações" data-i18n-title="acceptAllTitle"><i class="fa-solid fa-check-double text-green-600 text-lg"></i><span data-i18n="acceptAllBtn">Aceitar</span></button>
                    <button onclick="WordPro.rejectAllChanges()" class="tool-btn-lg" title="Rejeitar Todas Alterações" data-i18n-title="rejectAllTitle"><i class="fa-solid fa-xmark text-red-600 text-lg"></i><span data-i18n="rejectAllBtn">Rejeitar</span></button>
                    <button onclick="formatDoc('removeFormat')" class="tool-btn-lg"><i class="fa-solid fa-broom text-amber-600 text-lg"></i><span data-i18n="clearAll">Limpar Tudo</span></button>
                </div>
                <span class="ribbon-group-label" data-i18n="grpReview">Revisão</span>
            </div>
        </div>

        <!-- TAB: EXIBIR -->
        <div id="tab-view" class="hidden items-center gap-2 h-full">
            <div class="ribbon-group">
                <div class="ribbon-group-content gap-2">
                    <button onclick="toggleRuler()" class="tool-btn-lg active"><i class="fa-solid fa-ruler-horizontal text-lg"></i><span data-i18n="ruler">Régua</span></button>
                    <button onclick="toggleDarkMode()" class="tool-btn-lg"><i class="fa-solid fa-circle-half-stroke text-lg"></i><span data-i18n="darkMode">Modo Escuro</span></button>
                    <button onclick="setZoom(1)" class="tool-btn-lg"><i class="fa-solid fa-magnifying-glass-plus text-lg"></i><span>100%</span></button>
                </div>
                <span class="ribbon-group-label" data-i18n="grpView">Visualização</span>
            </div>
        </div>

    </div>

    <!-- 4. Visual Ruler -->
    <div id="rulerBar" class="ruler">
        <span class="opacity-60 font-mono tracking-widest">|...1...|...2...|...3...|...4...|...5...|...6...|...7...|...8...|...9...|...10...|...11...|...12...|...13...|...14...|...15...|...16...|...17...|...18...|</span>
    </div>

    <!-- 5. Main Document Workspace -->
    <main class="flex-1 overflow-auto flex justify-center relative p-8 select-text">
        <button id="focusExitBtn" onclick="toggleFocusMode()" class="hidden fixed top-4 right-4 bg-red-600 text-white font-bold px-4 py-2 rounded-xl z-50 text-xs shadow-2xl">
            <span data-i18n="exitFocus">✕ Sair do Modo Foco (ESC)</span>
        </button>

        <div id="pagesContainer" class="pages-container">
            <div class="word-page" data-page-number="1">
                <!-- Cabeçalho A4 -->
                <div class="page-header-zone" title="Duplo clique para editar cabeçalho">
                    <div class="page-header-content" contenteditable="false">WordClone Suite</div>
                </div>

                <!-- Corpo Útil da Folha A4 (Editável) -->
                <div class="page-body-zone" contenteditable="true" spellcheck="true">
                    <h1 class="text-3xl font-extrabold mb-4 text-gray-900" style="color: #185abd;">Documento sem título</h1>
                    <p class="mb-4">Este é o seu processador de texto <strong>WordClone</strong> na suíte OfficeClone. Você pode digitar textos com formatação completa, títulos, fontes, tabelas, imagens e exportar diretamente para arquivos .DOCX legítimos (Office Open XML)!</p>
                    <p>Comece a digitar aqui...</p>
                </div>

                <!-- Rodapé A4 -->
                <div class="page-footer-zone" title="Duplo clique para editar rodapé">
                    <div class="page-footer-content" contenteditable="false"></div>
                    <div class="page-number-display">Página 1 de 1</div>
                </div>
            </div>
        </div>
    </main>

    <!-- 6. Bottom Status Bar -->
    <footer class="bg-gray-100 dark:bg-gray-900 border-t border-gray-300 dark:border-gray-800 px-4 py-1 text-xs text-gray-600 dark:text-gray-400 flex justify-between items-center select-none z-30">
        <div class="flex items-center gap-4">
            <span id="pageCountLabel"><i class="fa-regular fa-file mr-1"></i> Página 1 de 1</span>
            <span id="wordCountLabel">28 palavras</span>
            <span id="charCountLabel">198 caracteres</span>
            <span id="langIndicator"><i class="fa-solid fa-globe mr-1"></i> <span data-i18n="langName">Português (Brasil)</span></span>
        </div>
        <div class="flex items-center gap-4">
            <span id="autoSaveIndicator" class="text-green-600 dark:text-green-400 font-semibold"><i class="fa-solid fa-cloud-arrow-up mr-1"></i> <span data-i18n="statusSaved">Salvo Localmente</span></span>
            <div class="flex items-center gap-2">
                <button onclick="changeZoom(-0.1)" class="hover:text-blue-600 font-bold px-1">-</button>
                <input type="range" id="zoomSlider" min="50" max="200" value="100" oninput="setZoom(this.value/100)" class="w-20 h-1.5 bg-gray-300 rounded cursor-pointer">
                <button onclick="changeZoom(0.1)" class="hover:text-blue-600 font-bold px-1">+</button>
                <span id="zoomLabel" class="w-10 text-right">100%</span>
            </div>
        </div>
    </footer>

    <!-- File Menu Drawer Modal -->
    <div id="fileDrawerModal" class="fixed inset-0 bg-black/60 hidden z-50" onclick="closeFileDrawer()">
        <div class="w-80 h-full bg-[#185abd] text-white p-6 shadow-2xl flex flex-col justify-between" onclick="event.stopPropagation()">
            <div class="space-y-4">
                <div class="flex items-center gap-2.5 pb-4 border-b border-blue-400/30">
                    <i class="fa-solid fa-file-word text-3xl"></i>
                    <div>
                        <h2 class="font-bold text-lg leading-tight" data-i18n="drawerTitle">WordClone Pro</h2>
                        <span class="text-xs text-blue-200" data-i18n="drawerSubtitle">OfficeClone Suite</span>
                    </div>
                </div>

                <div class="space-y-1">
                    <button onclick="newDocument(); closeFileDrawer();" class="w-full text-left px-3 py-2.5 hover:bg-blue-800 rounded-lg text-sm font-semibold flex items-center gap-3"><i class="fa-regular fa-file"></i> <span data-i18n="drawerNew">Novo Documento</span></button>
                    <label class="w-full text-left px-3 py-2.5 hover:bg-blue-800 rounded-lg text-sm font-semibold flex items-center gap-3 cursor-pointer">
                        <i class="fa-solid fa-folder-open text-amber-300"></i>
                        <div class="flex flex-col">
                            <span data-i18n="drawerOpen">Abrir Documento</span>
                            <span class="text-[10.5px] text-blue-200 font-normal">DOCX, DOC, ODT, RTF, TXT, PDF, HTML, PAGES...</span>
                        </div>
                        <input type="file" accept=".docx,.doc,.docm,.dot,.dotx,.odt,.ott,.fodt,.rtf,.txt,.html,.htm,.md,.wps,.wpd,.pages,.pdf" class="hidden" onchange="uploadWordDocument(event); closeFileDrawer();">
                    </label>
                    <button onclick="saveDocument(); closeFileDrawer();" class="w-full text-left px-3 py-2.5 hover:bg-blue-800 rounded-lg text-sm font-semibold flex items-center gap-3"><i class="fa-regular fa-floppy-disk"></i> <span data-i18n="drawerSave">Salvar Agora</span></button>
                    <button onclick="WordPro.openCloudManager(); closeFileDrawer();" class="w-full text-left px-3 py-2.5 hover:bg-blue-800 rounded-lg text-sm font-semibold flex items-center gap-3"><i class="fa-solid fa-cloud text-sky-200"></i> <span>OfficeCloud (Nuvem)</span></button>
                    <button onclick="downloadAsDocx(); closeFileDrawer();" class="w-full text-left px-3 py-2.5 hover:bg-blue-800 rounded-lg text-sm font-semibold flex items-center gap-3"><i class="fa-solid fa-file-word text-blue-300"></i> <span data-i18n="drawerDownload">Baixar como .DOCX (Word)</span></button>
                    <button onclick="window.print(); closeFileDrawer();" class="w-full text-left px-3 py-2.5 hover:bg-blue-800 rounded-lg text-sm font-semibold flex items-center gap-3"><i class="fa-solid fa-file-pdf text-red-300"></i> <span data-i18n="drawerPrint">Exportar como PDF / Imprimir</span></button>
                    <button onclick="downloadAsTxt(); closeFileDrawer();" class="w-full text-left px-3 py-2.5 hover:bg-blue-800 rounded-lg text-sm font-semibold flex items-center gap-3"><i class="fa-regular fa-file-lines text-gray-300"></i> <span>Baixar como Texto (.TXT)</span></button>
                    <button onclick="downloadAsHtml(); closeFileDrawer();" class="w-full text-left px-3 py-2.5 hover:bg-blue-800 rounded-lg text-sm font-semibold flex items-center gap-3"><i class="fa-solid fa-code text-green-300"></i> <span>Baixar como Web (.HTML)</span></button>
                </div>
            </div>

            <div class="pt-4 border-t border-blue-400/30 text-xs text-blue-200" data-i18n="drawerCopyright">
                OfficeClone® &copy; 2026. Todos os direitos reservados.
            </div>
        </div>
    </div>

    <!-- Scripts de Funcionalidade -->
    <script>
        let currentZoom = 1.0;
        let isAutoSaveEnabled = true;

        /* ==========================================================================
           MOTOR DE IDIOMAS BILÍNGUE (PT / EN) COM DETECÇÃO AUTOMÁTICA
           ========================================================================== */
        let currentLang = localStorage.getItem('office_lang') || localStorage.getItem('word_lang');
        if (!currentLang) {
            const navLang = (navigator.language || navigator.userLanguage || 'pt').toLowerCase();
            currentLang = navLang.startsWith('pt') ? 'pt' : 'en';
        }

        const i18nDict = {
            pt: {
                backToOffice: "Voltar ao OfficeClone",
                saveDoc: "Salvar (Ctrl+S)",
                undo: "Desfazer (Ctrl+Z)",
                redo: "Refazer (Ctrl+Y)",
                autoSave: "Salvamento Automático",
                saved: "Salvo",
                paused: "Pausado",
                searchPlaceholder: "Pesquisar no documento (Ctrl+F)...",
                darkModeTitle: "Alternar Modo Escuro/Claro",
                focusMode: "Modo Foco",
                openDocx: "Abrir Documento",
                downloadDocx: "Baixar .DOCX",
                tabFile: "Arquivo",
                tabHome: "Página Inicial",
                tabInsert: "Inserir",
                tabLayout: "Layout",
                tabReferences: "Referências",
                tabReview: "Revisão",
                tabView: "Exibir",
                paste: "Colar",
                pasteTitle: "Colar (Ctrl+V)",
                cutTitle: "Recortar (Ctrl+X)",
                copyTitle: "Copiar (Ctrl+C)",
                painter: "Pincel",
                painterTitle: "Pincel de Formatação (Clique 1x para aplicar, 2x para fixar)",
                grpClipboard: "Área de Transf.",
                increaseFontTitle: "Aumentar Fonte",
                decreaseFontTitle: "Diminuir Fonte",
                clearFormatTitle: "Limpar Formatação",
                boldTitle: "Negrito (Ctrl+B)",
                italicTitle: "Itálico (Ctrl+I)",
                underlineTitle: "Sublinhado (Ctrl+U)",
                strikeTitle: "Tachado",
                subscriptTitle: "Subscrito",
                superscriptTitle: "Sobrescrito",
                fontColorTitle: "Cor da Fonte",
                highlightColorTitle: "Cor de Realce",
                grpFont: "Fonte",
                bulletListTitle: "Lista com Marcadores",
                numberListTitle: "Lista Numerada",
                outdentTitle: "Diminuir Recuo",
                indentTitle: "Aumentar Recuo",
                lineSpacingTitle: "Espaçamento entre Linhas (ABNT 1.5)",
                alignLeftTitle: "Alinhar à Esquerda (Ctrl+L)",
                alignCenterTitle: "Centralizar (Ctrl+E)",
                alignRightTitle: "Alinhar à Direita (Ctrl+R)",
                alignJustifyTitle: "Justificado Real ABNT (Ctrl+J)",
                grpParagraph: "Parágrafo",
                styleNormal: "Normal",
                styleH1: "Título 1",
                styleH2: "Título 2",
                styleQuote: "Citação",
                grpStyles: "Estilos Rápidos",
                find: "Localizar",
                findTitle: "Localizar no Documento (Ctrl+F)",
                replace: "Substituir",
                replaceTitle: "Localizar e Substituir (Ctrl+H)",
                grpEditing: "Edição",
                promptToDoc: "Prompt-to-Doc",
                proofread: "Revisão Gramatical",
                proofreadTitle: "Corrigir Ortografia e Concordância Gramatical",
                toneAcademic: "Tom Acadêmico",
                toneAcademicTitle: "Mudar Tom para Acadêmico ABNT",
                expand: "Expandir",
                expandTitle: "Expandir Parágrafo",
                summarize: "Resumir",
                summarizeTitle: "Resumir em Tópicos Executivos",
                grpAi: "🤖 IA Copilot",
                generateAi: "Gerar c/ IA",
                generateAiTitle: "Gerar Minuta ou Documento com IA",
                table: "Tabela ▼",
                tableTitle: "Inserir Tabela Dinâmica com Grade",
                image: "Imagem",
                line: "Linha",
                pageBreak: "Quebra Pág.",
                pageBreakTitle: "Quebra de Página A4 (Ctrl+Enter)",
                header: "Cabeçalho",
                headerTitle: "Editar Cabeçalho (ou duplo clique no topo da página)",
                footer: "Rodapé",
                footerTitle: "Editar Rodapé (ou duplo clique na base da página)",
                link: "Link",
                grpElements: "Elementos",
                marginsAbnt: "Margens ABNT",
                marginsAbntTitle: "Margens ABNT: Superior 3cm, Esquerda 3cm, Direita 2cm, Inferior 2cm",
                marginsNormal: "Margem Padrão",
                marginsNormalTitle: "Margens Normais Office (2,54 cm)",
                marginsNarrow: "Margem Estreita",
                marginsNarrowTitle: "Margens Estreitas (1,27 cm)",
                portrait: "Retrato",
                landscape: "Paisagem",
                grpPageSetup: "Configuração de Página",
                wordCount: "Contagem",
                clearAll: "Limpar Tudo",
                grpReview: "Revisão",
                ruler: "Régua",
                darkMode: "Modo Escuro",
                grpView: "Visualização",
                exitFocus: "✕ Sair do Modo Foco (ESC)",
                statusSaved: "Salvo Localmente",
                langName: "Português (Brasil)",
                wordsSuffix: "palavras",
                charsSuffix: "caracteres",
                drawerTitle: "WordClone Pro",
                drawerSubtitle: "Suíte OfficeClone®",
                drawerNew: "Novo Documento",
                drawerOpen: "Abrir Documento",
                drawerSave: "Salvar Agora",
                btnRecover: "Recuperar",
                btnRecoverTitle: "Recuperar versões locais anteriores",
                drawerDownload: "Baixar como .DOCX",
                drawerPrint: "Imprimir / Salvar PDF",
                drawerCopyright: "OfficeClone® © 2026. Todos os direitos reservados."
            },
            en: {
                backToOffice: "Back to OfficeClone",
                saveDoc: "Save (Ctrl+S)",
                undo: "Undo (Ctrl+Z)",
                redo: "Redo (Ctrl+Y)",
                autoSave: "Auto-save",
                saved: "Saved",
                paused: "Paused",
                searchPlaceholder: "Search in document (Ctrl+F)...",
                darkModeTitle: "Toggle Dark/Light Mode",
                focusMode: "Focus Mode",
                openDocx: "Open Document",
                downloadDocx: "Download .DOCX",
                tabFile: "File",
                tabHome: "Home",
                tabInsert: "Insert",
                tabLayout: "Layout",
                tabReferences: "References",
                tabReview: "Review",
                tabView: "View",
                paste: "Paste",
                pasteTitle: "Paste (Ctrl+V)",
                cutTitle: "Cut (Ctrl+X)",
                copyTitle: "Copy (Ctrl+C)",
                painter: "Painter",
                painterTitle: "Format Painter (Click 1x to apply, 2x to lock)",
                grpClipboard: "Clipboard",
                increaseFontTitle: "Increase Font Size",
                decreaseFontTitle: "Decrease Font Size",
                clearFormatTitle: "Clear Formatting",
                boldTitle: "Bold (Ctrl+B)",
                italicTitle: "Italic (Ctrl+I)",
                underlineTitle: "Underline (Ctrl+U)",
                strikeTitle: "Strikethrough",
                subscriptTitle: "Subscript",
                superscriptTitle: "Superscript",
                fontColorTitle: "Font Color",
                highlightColorTitle: "Highlight Color",
                grpFont: "Font",
                bulletListTitle: "Bullet List",
                numberListTitle: "Numbered List",
                outdentTitle: "Decrease Indent",
                indentTitle: "Increase Indent",
                lineSpacingTitle: "Line Spacing (ABNT 1.5)",
                alignLeftTitle: "Align Left (Ctrl+L)",
                alignCenterTitle: "Center (Ctrl+E)",
                alignRightTitle: "Align Right (Ctrl+R)",
                alignJustifyTitle: "Real Justified (Ctrl+J)",
                grpParagraph: "Paragraph",
                styleNormal: "Normal",
                styleH1: "Heading 1",
                styleH2: "Heading 2",
                styleQuote: "Quote",
                grpStyles: "Quick Styles",
                find: "Find",
                findTitle: "Find in Document (Ctrl+F)",
                replace: "Replace",
                replaceTitle: "Find and Replace (Ctrl+H)",
                grpEditing: "Editing",
                promptToDoc: "Prompt-to-Doc",
                proofread: "Proofread",
                proofreadTitle: "Fix Spelling and Grammar",
                toneAcademic: "Academic Tone",
                toneAcademicTitle: "Change Tone to Academic (ABNT)",
                expand: "Expand",
                expandTitle: "Expand Paragraph",
                summarize: "Summarize",
                summarizeTitle: "Summarize into Executive Bullets",
                grpAi: "🤖 Copilot AI",
                generateAi: "AI Generate",
                generateAiTitle: "Generate Draft or Document with AI",
                table: "Table ▼",
                tableTitle: "Insert Dynamic Grid Table",
                image: "Image",
                line: "Line",
                pageBreak: "Page Break",
                pageBreakTitle: "A4 Page Break (Ctrl+Enter)",
                header: "Header",
                headerTitle: "Edit Header (or double-click top of page)",
                footer: "Footer",
                footerTitle: "Edit Footer (or double-click bottom of page)",
                link: "Link",
                grpElements: "Elements",
                marginsAbnt: "ABNT Margins",
                marginsAbntTitle: "ABNT Margins: Top 3cm, Left 3cm, Right 2cm, Bottom 2cm",
                marginsNormal: "Normal Margins",
                marginsNormalTitle: "Standard Office Margins (2.54 cm)",
                marginsNarrow: "Narrow Margins",
                marginsNarrowTitle: "Narrow Margins (1.27 cm)",
                portrait: "Portrait",
                landscape: "Landscape",
                pageDesign: "Page/Border",
                pageDesignTitle: "Page Color and Border",
                autoToc: "Auto TOC",
                autoTocTitle: "Insert or Update Automatic Table of Contents",
                footnote: "Footnote",
                footnoteTitle: "Insert Footnote",
                captionFig: "Fig. Caption",
                captionFigTitle: "Figure Caption",
                captionTab: "Table Caption",
                captionTabTitle: "Table Caption",
                abntTitle: "ABNT NBR 6023 Citations and References",
                grpPageSetup: "Page Setup",
                wordCount: "Word Count",
                commentsBtn: "Comments",
                commentsTitle: "Margin Comments",
                trackChangesBtn: "Track Changes",
                trackChangesTitle: "Track Changes (Insertions/Deletions)",
                acceptAllBtn: "Accept",
                acceptAllTitle: "Accept All Changes",
                rejectAllBtn: "Reject",
                rejectAllTitle: "Reject All Changes",
                clearAll: "Clear All",
                grpReview: "Review",
                ruler: "Ruler",
                darkMode: "Dark Mode",
                grpView: "View",
                exitFocus: "✕ Exit Focus Mode (ESC)",
                statusSaved: "Saved Locally",
                langName: "English (US)",
                wordsSuffix: "words",
                charsSuffix: "characters",
                drawerTitle: "WordClone Pro",
                drawerSubtitle: "OfficeClone® Suite",
                drawerNew: "New Document",
                drawerOpen: "Open Document",
                drawerSave: "Save Now",
                btnRecover: "Recover",
                btnRecoverTitle: "Recover previous local versions",
                drawerDownload: "Download as .DOCX",
                drawerPrint: "Print / Save PDF",
                drawerCopyright: "OfficeClone® © 2026. All rights reserved."
            }
        };

        function setWordLanguage(lang, notify = true) {
            currentLang = lang;
            localStorage.setItem('office_lang', lang);
            localStorage.setItem('word_lang', lang);
            applyWordTranslations(notify);
        }

        function applyWordTranslations(notify = false) {
            document.documentElement.setAttribute('data-office-lang', currentLang === 'en' ? 'en' : 'pt');
            const dict = i18nDict[currentLang] || i18nDict.pt;

            // Atualiza botões do seletor
            const btnPt = document.getElementById('wordLangBtnPt');
            const btnEn = document.getElementById('wordLangBtnEn');
            if (btnPt && btnEn) {
                if (currentLang === 'pt') {
                    btnPt.className = "px-2 py-0.5 rounded text-[10.5px] font-bold transition-all cursor-pointer bg-blue-600 text-white shadow-sm";
                    btnEn.className = "px-2 py-0.5 rounded text-[10.5px] font-bold transition-all cursor-pointer text-gray-500 hover:text-gray-900 dark:hover:text-white";
                } else {
                    btnPt.className = "px-2 py-0.5 rounded text-[10.5px] font-bold transition-all cursor-pointer text-gray-500 hover:text-gray-900 dark:hover:text-white";
                    btnEn.className = "px-2 py-0.5 rounded text-[10.5px] font-bold transition-all cursor-pointer bg-blue-600 text-white shadow-sm";
                }
            }

            // Textos
            document.querySelectorAll('[data-i18n]').forEach(el => {
                const key = el.getAttribute('data-i18n');
                if (dict[key]) el.textContent = dict[key];
            });

            // Placeholders
            document.querySelectorAll('[data-i18n-ph]').forEach(el => {
                const key = el.getAttribute('data-i18n-ph');
                if (dict[key]) el.placeholder = dict[key];
            });

            // Tooltips
            document.querySelectorAll('[data-i18n-title]').forEach(el => {
                const key = el.getAttribute('data-i18n-title');
                if (dict[key]) el.title = dict[key];
            });

            // Status de auto-save
            const badge = document.getElementById('saveStatusBadge');
            if (badge) {
                badge.textContent = isAutoSaveEnabled ? dict.saved : dict.paused;
            }

            // Re-renderiza numeração de páginas e contagem
            if (window.WordPaginator && WordPaginator.updatePageNumbers) {
                WordPaginator.updatePageNumbers();
            }
            updateWordCount();

            // Re-renderiza GoogleAuth UI se necessário
            if (window.GoogleAuth && GoogleAuth.renderAuthUI) {
                GoogleAuth.renderAuthUI();
            }

            if (notify && typeof WordTypography !== 'undefined' && WordTypography.showToast) {
                WordTypography.showToast(currentLang === 'pt' ? '🇧🇷 Idioma alterado para Português!' : '🇺🇸 Language set to English!');
            }
        }

        function switchRibbonTab(tabName) {
            document.querySelectorAll('.ribbon-tab').forEach(t => t.classList.remove('active'));
            const activeTab = document.querySelector(`.ribbon-tab[data-tab="${tabName}"]`);
            if (activeTab) activeTab.classList.add('active');

            ['home', 'insert', 'layout', 'references', 'review', 'view'].forEach(t => {
                const el = document.getElementById(`tab-${t}`);
                if (el) el.classList.add('hidden');
            });
            const target = document.getElementById(`tab-${tabName}`);
            if (target) {
                target.classList.remove('hidden');
                target.classList.add('flex');
            }
        }

        function openFileDrawer() { document.getElementById('fileDrawerModal').classList.remove('hidden'); }
        function closeFileDrawer() { document.getElementById('fileDrawerModal').classList.add('hidden'); }

        function toggleDarkMode() {
            document.body.classList.toggle('dark-mode');
            const isDark = document.body.classList.contains('dark-mode');
            localStorage.setItem('word_darkmode', isDark ? '1' : '0');
        }

        function toggleFocusMode() {
            document.body.classList.toggle('focus-mode');
            const isFocus = document.body.classList.contains('focus-mode');
            const exitBtn = document.getElementById('focusExitBtn');
            if (isFocus) exitBtn.classList.remove('hidden');
            else exitBtn.classList.add('hidden');
        }

        function toggleRuler() {
            const ruler = document.getElementById('rulerBar');
            ruler.classList.toggle('hidden');
        }

        function toggleAutoSave() {
            isAutoSaveEnabled = !isAutoSaveEnabled;
            const toggle = document.getElementById('autoSaveToggle');
            const pin = toggle.querySelector('div');
            if (isAutoSaveEnabled) {
                toggle.className = "w-8 h-4 bg-blue-600 rounded-full relative cursor-pointer transition-all";
                pin.className = "w-3 h-3 bg-white rounded-full absolute top-0.5 right-0.5 transition-all";
                document.getElementById('saveStatusBadge').textContent = "Salvo";
            } else {
                toggle.className = "w-8 h-4 bg-gray-400 rounded-full relative cursor-pointer transition-all";
                pin.className = "w-3 h-3 bg-white rounded-full absolute top-0.5 left-0.5 transition-all";
                document.getElementById('saveStatusBadge').textContent = "Pausado";
            }
        }

        let savedWordSelectionRange = null;
        let currentFontColor = '#dc2626';
        let currentHiliteColor = '#facc15';

        function saveWordSelection() {
            try {
                const sel = window.getSelection();
                if (sel && sel.rangeCount > 0) {
                    const range = sel.getRangeAt(0);
                    let container = range.commonAncestorContainer;
                    if (container.nodeType === Node.TEXT_NODE) container = container.parentNode;
                    if (container && container.closest && container.closest('.page-body-zone')) {
                        savedWordSelectionRange = range.cloneRange();
                    }
                }
            } catch (e) {}
        }

        function restoreWordSelection() {
            try {
                if (savedWordSelectionRange) {
                    const sel = window.getSelection();
                    sel.removeAllRanges();
                    sel.addRange(savedWordSelectionRange);
                    return true;
                }
            } catch (e) {}
            return false;
        }

        // Função de Colar da Área de Transferência (Clipboard API + Fallback)
        async function pasteFromClipboard() {
            restoreWordSelection();
            let target = document.activeElement;
            if (!target || !target.classList.contains('page-body-zone')) {
                target = document.querySelector('.page-body-zone');
            }
            if (target) {
                target.focus();
                restoreWordSelection();
            }

            let pasted = false;

            // 1. Tenta API moderna do Clipboard assíncrono (HTML ou Texto formatado)
            if (navigator.clipboard && navigator.clipboard.read) {
                try {
                    const items = await navigator.clipboard.read();
                    for (const item of items) {
                        if (item.types.includes('text/html')) {
                            const blob = await item.getType('text/html');
                            const html = await blob.text();
                            if (html) {
                                restoreWordSelection();
                                document.execCommand('insertHTML', false, html);
                                pasted = true;
                                break;
                            }
                        }
                        if (item.types.includes('text/plain')) {
                            const blob = await item.getType('text/plain');
                            const text = await blob.text();
                            if (text) {
                                restoreWordSelection();
                                document.execCommand('insertText', false, text);
                                pasted = true;
                                break;
                            }
                        }
                    }
                } catch (err) {
                    console.log('Clipboard.read restrito pelo navegador, tentando fallback readText...', err);
                }
            }

            // 2. Fallback Clipboard readText
            if (!pasted && navigator.clipboard && navigator.clipboard.readText) {
                try {
                    const text = await navigator.clipboard.readText();
                    if (text) {
                        restoreWordSelection();
                        document.execCommand('insertText', false, text);
                        pasted = true;
                    }
                } catch (err) {
                    console.log('Clipboard.readText restrito:', err);
                }
            }

            // 3. Fallback execCommand('paste')
            if (!pasted) {
                try {
                    restoreWordSelection();
                    pasted = document.execCommand('paste');
                } catch (e) {
                    pasted = false;
                }
            }

            if (pasted) {
                saveWordSelection();
                handleEditorInput();
                if (window.WordPaginator && typeof WordPaginator.showToast === 'function') {
                    WordPaginator.showToast('📋 Conteúdo colado com sucesso!');
                }
            } else {
                if (window.WordPaginator && typeof WordPaginator.showToast === 'function') {
                    WordPaginator.showToast('📋 Pressione Ctrl+V para colar do seu dispositivo');
                } else {
                    alert('Por segurança do seu navegador, use o atalho Ctrl+V para colar no documento.');
                }
            }
        }

        function formatDoc(cmd, value = null) {
            restoreWordSelection();

            // Para comandos de bloco e listas, styleWithCSS DEVE ser false
            const isStructural = ['formatBlock', 'insertUnorderedList', 'insertOrderedList', 'outdent', 'indent'].includes(cmd);
            try { 
                document.execCommand('styleWithCSS', false, !isStructural); 
            } catch (e) {}

            let success = false;
            if (cmd === 'formatBlock') {
                applyQuickStyle(value);
                return;
            } else if (cmd === 'insertUnorderedList' || cmd === 'insertOrderedList') {
                applyListFormat(cmd);
                return;
            } else if (cmd === 'hiliteColor') {
                success = document.execCommand('hiliteColor', false, value);
                if (!success) {
                    success = document.execCommand('backColor', false, value);
                }
            } else {
                success = document.execCommand(cmd, false, value);
            }

            const activeZone = document.activeElement && document.activeElement.classList.contains('page-body-zone')
                ? document.activeElement
                : document.querySelector('.page-body-zone');
            if (activeZone) activeZone.focus();
            saveWordSelection();
            handleEditorInput();
            updateRibbonStylesState();
        }

        function applyQuickStyle(tag) {
            restoreWordSelection();
            try { document.execCommand('styleWithCSS', false, false); } catch (e) {}

            const cleanTag = (tag || 'p').replace(/[<>]/g, '').toLowerCase();

            // Identifica bloco atual sob a seleção
            const sel = window.getSelection();
            let currentBlock = null;
            if (sel && sel.rangeCount > 0) {
                let node = sel.getRangeAt(0).commonAncestorContainer;
                if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
                if (node && node.closest) {
                    currentBlock = node.closest('h1, h2, h3, blockquote, p, div');
                }
            }

            // Alternar: se já estiver com esse título, reverter para 'p'
            let targetTag = cleanTag;
            if (currentBlock && currentBlock.tagName.toLowerCase() === cleanTag && cleanTag !== 'p') {
                targetTag = 'p';
            }

            let success = false;
            // 1. Tenta formato com delimitador angular <tag> (padrão Blink / WebKit / Firefox / IE)
            try {
                success = document.execCommand('formatBlock', false, `<${targetTag}>`);
            } catch (e) {}

            // 2. Se falhou, tenta sem delimitadores
            if (!success) {
                try {
                    success = document.execCommand('formatBlock', false, targetTag);
                } catch (e) {}
            }

            // 3. Fallback estrutural DOM direto se execCommand falhar
            if (!success && currentBlock && currentBlock.closest('.page-body-zone')) {
                const newEl = document.createElement(targetTag);
                newEl.innerHTML = currentBlock.innerHTML;
                if (currentBlock.style.textAlign) newEl.style.textAlign = currentBlock.style.textAlign;
                currentBlock.parentNode.replaceChild(newEl, currentBlock);

                const newRange = document.createRange();
                newRange.selectNodeContents(newEl);
                newRange.collapse(false);
                sel.removeAllRanges();
                sel.addRange(newRange);
                success = true;
            }

            const activeZone = document.activeElement && document.activeElement.classList.contains('page-body-zone')
                ? document.activeElement
                : document.querySelector('.page-body-zone');
            if (activeZone) activeZone.focus();
            saveWordSelection();
            handleEditorInput();
            updateRibbonStylesState();
            if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
        }

        function applyListFormat(type) {
            restoreWordSelection();
            try { document.execCommand('styleWithCSS', false, false); } catch (e) {}

            let success = false;
            try {
                success = document.execCommand(type, false, null);
            } catch (e) {}

            // Fallback robusto se a seleção estiver em texto isolado ou formato não manipulável
            if (!success) {
                const sel = window.getSelection();
                if (sel && sel.rangeCount > 0) {
                    const range = sel.getRangeAt(0);
                    let container = range.commonAncestorContainer;
                    if (container.nodeType === Node.TEXT_NODE) container = container.parentElement;
                    const bodyZone = container.closest('.page-body-zone');
                    if (bodyZone) {
                        const listTag = (type === 'insertOrderedList') ? 'ol' : 'ul';
                        const selectedText = range.toString().trim();
                        if (selectedText) {
                            const lines = selectedText.split(/\r?\n/).filter(l => l.trim().length > 0);
                            const listEl = document.createElement(listTag);
                            lines.forEach(line => {
                                const li = document.createElement('li');
                                li.textContent = line;
                                listEl.appendChild(li);
                            });
                            range.deleteContents();
                            range.insertNode(listEl);
                            success = true;
                        }
                    }
                }
            }

            const activeZone = document.activeElement && document.activeElement.classList.contains('page-body-zone')
                ? document.activeElement
                : document.querySelector('.page-body-zone');
            if (activeZone) activeZone.focus();
            saveWordSelection();
            handleEditorInput();
            updateRibbonStylesState();
            if (window.WordPaginator) WordPaginator.triggerPaginationDebounce();
        }

        function updateRibbonStylesState() {
            try {
                const sel = window.getSelection();
                let blockTag = 'p';
                let inUl = false;
                let inOl = false;

                if (sel && sel.rangeCount > 0) {
                    let node = sel.getRangeAt(0).startContainer;
                    if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;

                    if (node && node.closest && node.closest('.page-body-zone')) {
                        const h1 = node.closest('h1');
                        const h2 = node.closest('h2');
                        const quote = node.closest('blockquote');
                        const ul = node.closest('ul');
                        const ol = node.closest('ol');

                        if (h1) blockTag = 'h1';
                        else if (h2) blockTag = 'h2';
                        else if (quote) blockTag = 'blockquote';
                        else blockTag = 'p';

                        inUl = !!ul || (document.queryCommandState ? document.queryCommandState('insertUnorderedList') : false);
                        inOl = !!ol || (document.queryCommandState ? document.queryCommandState('insertOrderedList') : false);
                    }
                }

                // Atualiza Estilos Rápidos
                ['p', 'h1', 'h2', 'blockquote'].forEach(tag => {
                    const btn = document.getElementById(`btnStyle_${tag}`);
                    if (btn) {
                        if (tag === blockTag) {
                            btn.classList.add('active');
                        } else {
                            btn.classList.remove('active');
                        }
                    }
                });

                // Atualiza Botões de Listas
                const btnUl = document.getElementById('btnList_ul');
                if (btnUl) {
                    if (inUl) {
                        btnUl.classList.add('bg-blue-100', 'text-blue-700', 'dark:bg-blue-900/50', 'dark:text-blue-300');
                    } else {
                        btnUl.classList.remove('bg-blue-100', 'text-blue-700', 'dark:bg-blue-900/50', 'dark:text-blue-300');
                    }
                }

                const btnOl = document.getElementById('btnList_ol');
                if (btnOl) {
                    if (inOl) {
                        btnOl.classList.add('bg-blue-100', 'text-blue-700', 'dark:bg-blue-900/50', 'dark:text-blue-300');
                    } else {
                        btnOl.classList.remove('bg-blue-100', 'text-blue-700', 'dark:bg-blue-900/50', 'dark:text-blue-300');
                    }
                }
            } catch (e) {}
        }

        function applyFontColor(color) {
            currentFontColor = color;
            const bar = document.getElementById('fontColorBar');
            if (bar) bar.style.backgroundColor = color;

            restoreWordSelection();
            try { document.execCommand('styleWithCSS', false, true); } catch (e) {}

            const sel = window.getSelection();
            if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
                // Aplica na seleção existente
                document.execCommand('foreColor', false, color);
            } else {
                // Sem texto selecionado: insere span com o estilo e cursor dentro para nova digitação
                let range = (sel && sel.rangeCount > 0) ? sel.getRangeAt(0) : null;
                let activeZone = document.querySelector('.page-body-zone');
                if (!range && activeZone) {
                    activeZone.focus();
                    const s = window.getSelection();
                    if (s.rangeCount > 0) range = s.getRangeAt(0);
                }
                if (range) {
                    const span = document.createElement('span');
                    span.style.color = color;
                    const textNode = document.createTextNode('\u200B'); // zero-width space
                    span.appendChild(textNode);
                    range.insertNode(span);

                    const newRange = document.createRange();
                    newRange.setStart(textNode, 1);
                    newRange.collapse(true);
                    const currentSel = window.getSelection();
                    currentSel.removeAllRanges();
                    currentSel.addRange(newRange);
                } else {
                    document.execCommand('foreColor', false, color);
                }
            }

            const activeZone = document.activeElement && document.activeElement.classList.contains('page-body-zone')
                ? document.activeElement
                : document.querySelector('.page-body-zone');
            if (activeZone) activeZone.focus();
            saveWordSelection();
            handleEditorInput();
            closeColorDropdowns();
        }

        function applyHiliteColor(color) {
            currentHiliteColor = color;
            const bar = document.getElementById('hiliteColorBar');
            if (bar) bar.style.backgroundColor = (color === 'transparent' || !color) ? 'transparent' : color;

            restoreWordSelection();
            try { document.execCommand('styleWithCSS', false, true); } catch (e) {}

            const sel = window.getSelection();
            if (!color || color === 'transparent') {
                // Remover realce
                if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
                    let success = document.execCommand('hiliteColor', false, 'rgba(0, 0, 0, 0)');
                    if (!success) {
                        success = document.execCommand('backColor', false, 'transparent');
                    }
                    if (!success) {
                        document.execCommand('removeFormat', false, null);
                    }
                }
            } else {
                if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
                    let success = document.execCommand('hiliteColor', false, color);
                    if (!success) {
                        document.execCommand('backColor', false, color);
                    }
                } else {
                    let range = (sel && sel.rangeCount > 0) ? sel.getRangeAt(0) : null;
                    let activeZone = document.querySelector('.page-body-zone');
                    if (!range && activeZone) {
                        activeZone.focus();
                        const s = window.getSelection();
                        if (s.rangeCount > 0) range = s.getRangeAt(0);
                    }
                    if (range) {
                        const span = document.createElement('span');
                        span.style.backgroundColor = color;
                        const textNode = document.createTextNode('\u200B');
                        span.appendChild(textNode);
                        range.insertNode(span);

                        const newRange = document.createRange();
                        newRange.setStart(textNode, 1);
                        newRange.collapse(true);
                        const currentSel = window.getSelection();
                        currentSel.removeAllRanges();
                        currentSel.addRange(newRange);
                    } else {
                        let success = document.execCommand('hiliteColor', false, color);
                        if (!success) document.execCommand('backColor', false, color);
                    }
                }
            }

            const activeZone = document.activeElement && document.activeElement.classList.contains('page-body-zone')
                ? document.activeElement
                : document.querySelector('.page-body-zone');
            if (activeZone) activeZone.focus();
            saveWordSelection();
            handleEditorInput();
            closeColorDropdowns();
        }

        function toggleColorDropdown(id) {
            saveWordSelection();
            const dropdown = document.getElementById(id);
            if (!dropdown) return;
            const isHidden = dropdown.classList.contains('hidden');
            closeColorDropdowns();
            if (isHidden) {
                dropdown.classList.remove('hidden');
            }
        }

        function closeColorDropdowns() {
            document.querySelectorAll('.word-color-dropdown').forEach(el => el.classList.add('hidden'));
        }

        // Fecha dropdowns de cores ao clicar fora
        document.addEventListener('click', (e) => {
            if (!e.target.closest('.color-split-btn')) {
                closeColorDropdowns();
            }
        });

        // Monitora seleção de texto no documento para salvar range e sincronizar Ribbon
        document.addEventListener('selectionchange', () => {
            saveWordSelection();
            updateRibbonStylesState();
        });
        document.addEventListener('mouseup', () => {
            saveWordSelection();
            updateRibbonStylesState();
        });
        document.addEventListener('keyup', () => {
            saveWordSelection();
            updateRibbonStylesState();
        });

        function changeFontSize(delta) {
            const select = document.querySelector('select[onchange*="fontSize"]');
            let current = parseInt(select.value);
            let next = Math.max(1, Math.min(7, current + delta));
            select.value = next;
            formatDoc('fontSize', next);
        }

        function cleanHtmlForStorage(rawHtml) {
            if (!rawHtml) return '';
            if (!rawHtml.includes('<script') && !rawHtml.includes('<link') && !rawHtml.includes('<iframe')) {
                return rawHtml;
            }
            const temp = document.createElement('div');
            temp.innerHTML = rawHtml;
            temp.querySelectorAll('script, link, iframe, object, embed').forEach(el => el.remove());
            return temp.innerHTML;
        }

        function setSaveBadge(status, text) {
            const badge = document.getElementById('saveStatusBadge');
            if (!badge) return;
            badge.textContent = text;
            badge.classList.remove('text-green-600', 'text-amber-600', 'text-red-600', 'font-bold', 'font-normal');
            if (status === 'error') {
                badge.classList.add('text-red-600', 'font-bold');
            } else if (status === 'warn' || status === 'idb') {
                badge.classList.add('text-amber-600', 'font-bold');
            } else {
                badge.classList.add('text-green-600', 'font-normal');
            }
        }

        const WordStorage = (() => {
            const DB_NAME = 'wordclone_db';
            const STORE = 'docs';
            let dbPromise = null;
            function openDb() {
                if (typeof indexedDB === 'undefined') return Promise.resolve(null);
                if (!dbPromise) {
                    dbPromise = new Promise((resolve) => {
                        try {
                            const req = indexedDB.open(DB_NAME, 1);
                            req.onupgradeneeded = () => {
                                const db = req.result;
                                if (!db.objectStoreNames.contains(STORE)) {
                                    db.createObjectStore(STORE, { keyPath: 'key' });
                                }
                            };
                            req.onsuccess = () => resolve(req.result);
                            req.onerror = () => resolve(null);
                        } catch (_) { resolve(null); }
                    });
                }
                return dbPromise;
            }
            async function put(key, val) {
                const db = await openDb();
                if (!db) return false;
                return new Promise((resolve) => {
                    try {
                        const tx = db.transaction(STORE, 'readwrite');
                        tx.objectStore(STORE).put({ key, ...val });
                        tx.oncomplete = () => resolve(true);
                        tx.onerror = () => resolve(false);
                    } catch (_) { resolve(false); }
                });
            }
            async function get(key) {
                const db = await openDb();
                if (!db) return null;
                return new Promise((resolve) => {
                    try {
                        const tx = db.transaction(STORE, 'readonly');
                        const req = tx.objectStore(STORE).get(key);
                        req.onsuccess = () => resolve(req.result || null);
                        req.onerror = () => resolve(null);
                    } catch (_) { resolve(null); }
                });
            }
            async function addSnapshot(title, html, reason = 'auto') {
                if (!html || !html.trim()) return;
                const existing = (await get('snapshots'))?.list || [];
                const item = { id: 'snap_' + Date.now(), title: title || 'Documento1', html, savedAt: new Date().toISOString(), reason, chars: html.length };
                const list = [item, ...existing].slice(0, 5);
                await put('snapshots', { list });
            }
            return { put, get, addSnapshot };
        })();

        const WordRecovery = {
            async openModal() {
                let modal = document.getElementById('wordRecoveryModal');
                if (!modal) {
                    modal = document.createElement('div');
                    modal.id = 'wordRecoveryModal';
                    modal.className = 'ai-modal-backdrop';
                    modal.innerHTML = `
                        <div class="ai-modal-box" style="max-width:520px;">
                            <div class="ai-modal-header">
                                <span class="font-bold text-sm"><i class="fa-solid fa-clock-rotate-left text-blue-600 mr-1"></i> Recuperação de Documento Local</span>
                                <button type="button" class="ai-modal-close" onclick="document.getElementById('wordRecoveryModal').classList.add('hidden')"><i class="fa-solid fa-xmark"></i></button>
                            </div>
                            <div class="ai-modal-body" style="gap:8px; max-height:360px; overflow-y:auto;" id="wordRecoveryList"></div>
                            <div class="ai-modal-footer">
                                <button type="button" class="ai-btn-secondary" onclick="document.getElementById('wordRecoveryModal').classList.add('hidden')">Fechar</button>
                            </div>
                        </div>`;
                    document.body.appendChild(modal);
                }
                const listEl = document.getElementById('wordRecoveryList');
                listEl.innerHTML = '<div class="text-xs text-slate-500">Carregando versões locais...</div>';
                modal.classList.remove('hidden');

                const snaps = (await WordStorage.get('snapshots'))?.list || [];
                const idbAuto = await WordStorage.get('autosave');
                const items = [];
                if (idbAuto && idbAuto.html) {
                    items.push({ id: '__idb_autosave__', title: idbAuto.title || 'Autosave IndexedDB', html: idbAuto.html, savedAt: idbAuto.savedAt, reason: 'IndexedDB mais recente', chars: idbAuto.html.length });
                }
                snaps.forEach(s => items.push(s));

                if (!items.length) {
                    listEl.innerHTML = '<div class="text-xs text-slate-500">Nenhum snapshot de recuperação salvo ainda neste navegador.</div>';
                    return;
                }
                window._wordRecoveryItems = items;
                listEl.innerHTML = items.map((it, i) => `
                    <div class="flex items-center justify-between gap-3 p-2.5 rounded border border-slate-200 dark:border-slate-700">
                        <div class="min-w-0">
                            <div class="text-xs font-bold truncate">${String(it.title || 'Documento').replace(/</g,'&lt;')}</div>
                            <div class="text-[11px] text-slate-500">${it.savedAt ? new Date(it.savedAt).toLocaleString('pt-BR') : ''} • ${it.reason || 'snapshot'} (${Math.round((it.chars||0)/1024)} KB)</div>
                        </div>
                        <button type="button" onclick="WordRecovery.restore(${i})" class="px-2.5 py-1 bg-blue-600 hover:bg-blue-700 text-white rounded text-xs font-semibold flex-shrink-0">Restaurar</button>
                    </div>
                `).join('');
            },
            restore(idx) {
                const it = window._wordRecoveryItems?.[idx];
                if (!it || !it.html) return;
                if (!confirm(`Restaurar versão "${it.title}" de ${it.savedAt ? new Date(it.savedAt).toLocaleString('pt-BR') : ''}?`)) return;
                const firstBody = document.querySelector('.page-body-zone');
                if (firstBody) {
                    firstBody.innerHTML = cleanHtmlForStorage(it.html);
                    if (window.WordPaginator && typeof WordPaginator.checkPagination === 'function') {
                        setTimeout(() => WordPaginator.checkPagination(), 80);
                    }
                }
                const titleInput = document.getElementById('docTitleInput');
                if (titleInput && it.title) {
                    titleInput.value = it.title;
                    document.title = `${it.title} - WordClone Pro`;
                }
                updateWordCount();
                saveDocument();
                document.getElementById('wordRecoveryModal')?.classList.add('hidden');
            }
        };

        let _wordIdbWarned = false;
        let _lastWordSnapAt = 0;

        async function persistWordState(html, title, isManual = false) {
            const savedAt = new Date().toISOString();
            let lsOk = false;
            try {
                localStorage.setItem('freeword_autosave', html);
                localStorage.setItem('freeword_title', title);
                localStorage.setItem('freeword_saved_at', savedAt);
                lsOk = true;
            } catch (lsErr) {
                console.warn('Word localStorage quota/write error:', lsErr);
            }

            const idbOk = await WordStorage.put('autosave', { html, title, savedAt });
            if (isManual || Date.now() - _lastWordSnapAt > 120000) {
                _lastWordSnapAt = Date.now();
                await WordStorage.addSnapshot(title, html, isManual ? 'manual' : 'auto');
            }

            if (lsOk) {
                setSaveBadge('ok', isManual ? 'Salvo agora!' : 'Salvo');
                return true;
            }
            if (idbOk) {
                setSaveBadge('idb', 'Salvo (IndexedDB)');
                if (!_wordIdbWarned && window.WordPaginator?.showToast) {
                    _wordIdbWarned = true;
                    WordPaginator.showToast('⚠️ Documento grande salvo no IndexedDB local (limite de localStorage atingido).');
                }
                return true;
            }
            setSaveBadge('error', '⚠️ Erro ao salvar!');
            if (window.WordPaginator?.showToast) {
                WordPaginator.showToast('❌ Falha ao salvar no navegador! Exporte em .DOCX para não perder alterações.');
            }
            return false;
        }

        function handleEditorInput() {
            updateWordCount();
            if (window.WordPaginator && typeof WordPaginator.triggerPaginationDebounce === 'function') {
                WordPaginator.triggerPaginationDebounce();
            }
            if (!isAutoSaveEnabled) return;
            setSaveBadge('warn', 'Salvando...');
            let html = window.WordPaginator ? WordPaginator.getFullHtmlContent() : (document.querySelector('.page-body-zone')?.innerHTML || '');
            html = cleanHtmlForStorage(html);
            const title = document.getElementById('docTitleInput')?.value || 'Documento1';
            persistWordState(html, title, false);
        }

        async function saveDocument() {
            let html = window.WordPaginator ? WordPaginator.getFullHtmlContent() : (document.querySelector('.page-body-zone')?.innerHTML || '');
            html = cleanHtmlForStorage(html);
            const title = document.getElementById('docTitleInput')?.value || 'Documento1';
            const ok = await persistWordState(html, title, true);
            if (ok) {
                if (window.WordPaginator && typeof WordPaginator.showToast === 'function') {
                    WordPaginator.showToast('💾 Documento salvo com sucesso no navegador!');
                }
                setTimeout(() => {
                    const badge = document.getElementById('saveStatusBadge');
                    if (badge && badge.textContent === 'Salvo agora!') setSaveBadge('ok', 'Salvo');
                }, 2000);
            }
        }

        function handleTitleChange(val) {
            document.title = `${val} - WordClone Pro`;
            handleEditorInput();
        }

        function newDocument() {
            if (confirm("Deseja criar um novo documento em branco?")) {
                localStorage.removeItem('freeword_autosave');
                localStorage.removeItem('freeword_title');
                const container = document.getElementById('pagesContainer');
                if (container) {
                    container.innerHTML = '';
                    if (window.WordPaginator && typeof WordPaginator.createPageElement === 'function') {
                        const firstPage = WordPaginator.createPageElement(1);
                        const body = firstPage.querySelector('.page-body-zone');
                        body.innerHTML = `
                            <h1 class="text-3xl font-extrabold mb-4 text-gray-900" style="color: #185abd;">Documento sem título</h1>
                            <p class="mb-4">Comece a digitar seu novo trabalho acadêmico ou corporativo com formatação ABNT padrão...</p>
                        `;
                        container.appendChild(firstPage);
                        WordPaginator.bindPageEvents(firstPage);
                        WordPaginator.updatePageNumbers();
                        setTimeout(() => WordPaginator.checkPagination(), 100);
                        setTimeout(() => body.focus(), 150);
                    } else {
                        const page = document.createElement('div');
                        page.className = 'word-page';
                        page.dataset.pageNumber = '1';
                        page.innerHTML = `
                            <div class="page-header-zone"><div class="page-header-content" contenteditable="false">WordClone Suite</div></div>
                            <div class="page-body-zone" contenteditable="true" spellcheck="true">
                                <h1 class="text-3xl font-extrabold mb-4 text-gray-900" style="color: #185abd;">Documento sem título</h1>
                                <p class="mb-4">Comece a digitar seu novo trabalho acadêmico ou corporativo com formatação ABNT padrão...</p>
                            </div>
                            <div class="page-footer-zone"><div class="page-footer-content" contenteditable="false"></div><div class="page-number-display">Página 1 de 1</div></div>
                        `;
                        container.appendChild(page);
                    }
                }
                const titleInput = document.getElementById('docTitleInput');
                if (titleInput) titleInput.value = "Documento1";
                document.title = "Documento1 - WordClone Pro";
                const saveBadge = document.getElementById('saveStatusBadge');
                if (saveBadge) saveBadge.textContent = "Salvo";
                updateWordCount();
                if (window.WordPaginator && typeof WordPaginator.showToast === 'function') {
                    WordPaginator.showToast('📄 Novo documento criado!');
                }
            }
        }

        function loadContentIntoPages(htmlContent) {
            const container = document.getElementById('pagesContainer');
            if (container && window.WordPaginator) {
                container.innerHTML = '';
                const firstPage = WordPaginator.createPageElement(1);
                firstPage.querySelector('.page-body-zone').innerHTML = htmlContent;
                container.appendChild(firstPage);
                WordPaginator.bindPageEvents(firstPage);
                setTimeout(() => WordPaginator.checkPagination(), 120);
            } else {
                const body = document.querySelector('.page-body-zone');
                if (body) body.innerHTML = htmlContent;
            }
            handleEditorInput();
        }

        function showWordToast(msg) {
            if (window.WordPaginator && typeof WordPaginator.showToast === 'function') {
                WordPaginator.showToast(msg);
            } else if (window.DocxExporter && typeof DocxExporter.showToast === 'function') {
                DocxExporter.showToast(msg);
            } else if (window.WordTypography && typeof WordTypography.showToast === 'function') {
                WordTypography.showToast(msg);
            } else {
                console.log(msg);
            }
        }

        async function uploadWordDocument(event) {
            const file = event.target ? event.target.files[0] : event;
            if (!file) return;
            const docName = file.name.replace(/\.[^/.]+$/, "");
            document.getElementById('docTitleInput').value = docName;
            document.title = `${docName} - WordClone Pro`;

            const nameLower = file.name.toLowerCase();

            if (nameLower.endsWith('.docx')) {
                const reader = new FileReader();
                reader.onload = async function(loadEvent) {
                    const arrayBuffer = loadEvent.target.result;
                    let importWarnings = [];
                    if (window.JSZip) {
                        try {
                            const zip = await JSZip.loadAsync(arrayBuffer);
                            const docXmlFile = zip.file('word/document.xml');
                            const docXml = docXmlFile ? await docXmlFile.async('string') : '';
                            if (zip.file('word/comments.xml')) {
                                importWarnings.push(currentLang === 'en' ? 'Comments (word/comments.xml) are not imported into the editor and will not be preserved if overwritten.' : 'Comentários (word/comments.xml) não são importados para o editor e não serão preservados ao sobrescrever.');
                            }
                            if (/<w:(ins|del)\b/.test(docXml)) {
                                importWarnings.push(currentLang === 'en' ? 'Tracked revisions (<w:ins>/<w:del>) were detected; Mammoth renders plain text and will not preserve revision history.' : 'Revisões controladas (<w:ins>/<w:del>) detectadas; a importação exibe o texto final sem preservar o histórico de revisões.');
                            }
                            if (zip.file('word/footnotes.xml') || zip.file('word/endnotes.xml')) {
                                importWarnings.push(currentLang === 'en' ? 'Footnotes/endnotes detected; verify bottom notes before saving over the original file.' : 'Notas de rodapé/fim detectadas; confira o rodapé antes de sobrescrever o arquivo original.');
                            }
                            if (zip.file('word/vbaProject.bin') || /<w:drawing>/.test(docXml)) {
                                importWarnings.push(currentLang === 'en' ? 'Macros or floating Word drawings/shapes may have limited fidelity.' : 'Macros ou desenhos/formas flutuantes do Word podem ter fidelidade limitada.');
                            }
                        } catch (_) {}
                    }
                    mammoth.convertToHtml({ arrayBuffer: arrayBuffer })
                        .then(function(result) {
                            try {
                                loadContentIntoPages(result.value);
                                showWordToast(currentLang === 'en' ? '✅ .DOCX document opened successfully!' : '✅ Documento .DOCX aberto com sucesso!');
                                if (importWarnings.length) {
                                    setTimeout(() => showWordToast('⚠️ ' + importWarnings[0]), 2200);
                                }
                            } catch (renderErr) {
                                console.error('Erro ao paginar documento:', renderErr);
                            }
                        })
                        .catch(function(err) {
                            console.error('Erro Mammoth ao converter docx:', err);
                            alert("Erro ao ler a estrutura do arquivo .DOCX.");
                        });
                };
                reader.readAsArrayBuffer(file);
            } else if (nameLower.endsWith('.html') || nameLower.endsWith('.htm')) {
                const reader = new FileReader();
                reader.onload = function(e) {
                    try {
                        loadContentIntoPages(e.target.result);
                        showWordToast(`✅ Documento HTML aberto: ${file.name}`);
                    } catch (err) {
                        console.error('Erro ao carregar HTML:', err);
                    }
                };
                reader.readAsText(file);
            } else if (nameLower.endsWith('.txt')) {
                const reader = new FileReader();
                reader.onload = function(e) {
                    try {
                        const lines = e.target.result.split(/\r?\n/);
                        const html = lines.map(line => `<p>${line ? line.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;') : '<br>'}</p>`).join('');
                        loadContentIntoPages(html);
                        showWordToast(`✅ Arquivo de texto carregado: ${file.name}`);
                    } catch (err) {
                        console.error('Erro ao carregar TXT:', err);
                    }
                };
                reader.readAsText(file);
            } else if (nameLower.endsWith('.md') || nameLower.endsWith('.markdown')) {
                const reader = new FileReader();
                reader.onload = function(e) {
                    try {
                        const lines = e.target.result.split(/\r?\n/);
                        const html = lines.map(line => {
                            const esc = line.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
                            if (esc.startsWith('### ')) return `<h3>${esc.substring(4)}</h3>`;
                            if (esc.startsWith('## ')) return `<h2>${esc.substring(3)}</h2>`;
                            if (esc.startsWith('# ')) return `<h1>${esc.substring(2)}</h1>`;
                            if (esc.startsWith('- ') || esc.startsWith('* ')) return `<li>${esc.substring(2)}</li>`;
                            return `<p>${esc || '<br>'}</p>`;
                        }).join('');
                        loadContentIntoPages(html);
                        showWordToast(`✅ Markdown carregado: ${file.name}`);
                    } catch (err) {
                        console.error('Erro ao carregar Markdown:', err);
                    }
                };
                reader.readAsText(file);
            } else {
                // Formatos convertidos no servidor via LibreOffice:
                // .doc, .odt, .ott, .fodt, .rtf, .pdf, .docm, .dot, .dotx, .wps, .wpd, .pages, etc.
                showWordToast(`⏳ Convertendo ${file.name} no servidor...`);
                try {
                    const formData = new FormData();
                    formData.append('docfile', file);
                    const res = await fetch('api/convert_doc.php', {
                        method: 'POST',
                        body: formData
                    });
                    const result = await res.json();
                    if (result.success && result.data) {
                        const binaryStr = atob(result.data);
                        const len = binaryStr.length;
                        const bytes = new Uint8Array(len);
                        for (let i = 0; i < len; i++) {
                            bytes[i] = binaryStr.charCodeAt(i);
                        }
                        mammoth.convertToHtml({ arrayBuffer: bytes.buffer })
                            .then(function(mResult) {
                                try {
                                    loadContentIntoPages(mResult.value);
                                    showWordToast(`✅ Documento ${file.name} aberto com sucesso!`);
                                } catch (renderErr) {
                                    console.error('Erro ao paginar documento:', renderErr);
                                }
                            })
                            .catch(function(err) {
                                console.error('Erro Mammoth:', err);
                                alert("Erro ao renderizar o documento convertido.");
                            });
                    } else {
                        alert("Erro ao converter documento: " + (result.error || "Falha desconhecida."));
                    }
                } catch (err) {
                    console.error("Erro na conversão remota:", err);
                    alert("Falha de conexão ao converter documento.");
                }
            }

            if (event && event.target) event.target.value = '';
        }

        // Suporte a Arraste e Solte (Drag & Drop) de qualquer formato de documento
        window.addEventListener('dragover', (e) => {
            e.preventDefault();
            if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
        });
        window.addEventListener('drop', (e) => {
            e.preventDefault();
            if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {
                uploadWordDocument(e.dataTransfer.files[0]);
            }
        });

        async function downloadAsDocx() {
            const container = document.getElementById('pagesContainer');
            const title = (document.getElementById('docTitleInput').value || 'documento').trim();
            if (window.DocxExporter) {
                await DocxExporter.export(container, title);
            } else {
                alert('Módulo de exportação DOCX não disponível.');
            }
        }

        function downloadAsTxt() {
            const pages = document.querySelectorAll('.page-body-zone');
            let fullText = '';
            pages.forEach(p => {
                fullText += (p.innerText || '') + '\n\n';
            });
            const title = (document.getElementById('docTitleInput').value || 'documento').trim();
            const blob = new Blob([fullText], { type: 'text/plain;charset=utf-8' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = `${title}.txt`;
            a.click();
            URL.revokeObjectURL(url);
            showWordToast('✅ Documento .TXT baixado com sucesso!');
        }

        function downloadAsHtml() {
            const title = (document.getElementById('docTitleInput').value || 'documento').trim();
            let bodyHtml = '';
            document.querySelectorAll('.page-body-zone').forEach(p => {
                bodyHtml += p.innerHTML + '<hr style="page-break-after:always;border:none;margin:20px 0;">';
            });
            const fullHtml = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${title}</title><style>body{font-family:Arial,sans-serif;max-width:800px;margin:40px auto;padding:0 20px;line-height:1.6;color:#333;}</style></head><body>${bodyHtml}</body></html>`;
            const blob = new Blob([fullHtml], { type: 'text/html;charset=utf-8' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = `${title}.html`;
            a.click();
            URL.revokeObjectURL(url);
            showWordToast('✅ Documento .HTML baixado com sucesso!');
        }

        function insertTable() {
            if (window.WordTableManager) {
                WordTableManager.insertTable(3, 3);
            }
        }

        function insertHorizontalRule() { formatDoc('insertHorizontalRule'); }
        function insertPageBreak() {
            if (window.WordPaginator) {
                WordPaginator.insertPageBreak();
            } else {
                document.execCommand('insertHTML', false, '<div style="page-break-before: always; border-top: 1px dashed #cbd5e1; margin: 24px 0;"></div><p></p>');
            }
        }
        function insertLinkPrompt() {
            const url = prompt("Digite o link URL:");
            if (url) formatDoc('createLink', url);
        }

        function insertImageFile(event) {
            const file = event.target.files[0];
            if (!file) return;
            const activeZone = document.activeElement && document.activeElement.classList.contains('page-body-zone')
                ? document.activeElement
                : document.querySelector('.page-body-zone');
            if (window.WordImageManager) {
                WordImageManager.insertImageFile(file, activeZone);
            } else {
                const reader = new FileReader();
                reader.onload = function(e) {
                    document.execCommand('insertImage', false, e.target.result);
                    handleEditorInput();
                };
                reader.readAsDataURL(file);
            }
            event.target.value = '';
        }

        function setMargins(type) {
            if (window.WordPaginator) {
                WordPaginator.applyMargins(type);
            }
        }

        function setPageOrientation(orient) {
            const isLandscape = (orient === 'landscape');
            const pages = document.querySelectorAll('.word-page');
            pages.forEach(page => {
                if (isLandscape) {
                    page.style.width = '1123px';
                    page.style.height = '794px';
                    page.style.minHeight = '794px';
                    page.style.maxHeight = '794px';
                } else {
                    page.style.width = '794px';
                    page.style.height = '1123px';
                    page.style.minHeight = '1123px';
                    page.style.maxHeight = '1123px';
                }
            });
            if (window.WordPaginator) {
                WordPaginator.PAGE_WIDTH = isLandscape ? 1123 : 794;
                WordPaginator.PAGE_HEIGHT = isLandscape ? 794 : 1123;
                WordPaginator.renderRuler();
                WordPaginator.checkPagination();
            }
        }

        function setZoom(val) {
            currentZoom = parseFloat(val);
            const container = document.getElementById('pagesContainer');
            if (container) {
                container.style.transform = `scale(${currentZoom})`;
                container.style.transformOrigin = 'top center';
            }
            document.getElementById('zoomLabel').textContent = `${Math.round(currentZoom * 100)}%`;
            document.getElementById('zoomSlider').value = Math.round(currentZoom * 100);
        }

        function changeZoom(delta) {
            setZoom(Math.max(0.5, Math.min(2.0, currentZoom + delta)));
        }

        function updateWordCount() {
            const pages = document.querySelectorAll('.page-body-zone');
            let fullText = '';
            pages.forEach(p => { fullText += ' ' + (p.innerText || ''); });
            const words = fullText.trim() ? fullText.trim().split(/\s+/).length : 0;
            const chars = fullText.length;
            const wordLabel = document.getElementById('wordCountLabel');
            const charLabel = document.getElementById('charCountLabel');
            if (wordLabel) wordLabel.textContent = `${words} palavras`;
            if (charLabel) charLabel.textContent = `${chars} caracteres`;
        }

        function showWordCountModal() {
            const pages = document.querySelectorAll('.page-body-zone');
            let fullText = '';
            let paragraphs = 0;
            pages.forEach(p => {
                const text = (p.innerText || '');
                fullText += ' ' + text;
                const paras = text.split(/\n+/).filter(line => line.trim().length > 0);
                paragraphs += paras.length;
            });
            const trimmed = fullText.trim();
            const words = trimmed ? trimmed.split(/\s+/).length : 0;
            const charsWithSpaces = fullText.length;
            const charsNoSpaces = fullText.replace(/\s+/g, '').length;
            const totalPages = document.querySelectorAll('.a4-page').length || 1;
            const readingTimeMinutes = Math.max(1, Math.ceil(words / 200));

            const isEn = (typeof currentWordLang !== 'undefined' && currentWordLang === 'en');
            const title = isEn ? 'Word Count Statistics' : 'Contagem de Palavras';
            const closeTxt = isEn ? 'Close' : 'Fechar';

            let modal = document.getElementById('wordCountStatsModal');
            if (!modal) {
                modal = document.createElement('div');
                modal.id = 'wordCountStatsModal';
                modal.className = 'ai-modal-backdrop';
                modal.onclick = (e) => { if (e.target === modal) modal.classList.add('hidden'); };
                document.body.appendChild(modal);
            }

            modal.innerHTML = `
                <div class="ai-modal-box max-w-md shadow-2xl border border-gray-200 dark:border-gray-700 rounded-2xl bg-white dark:bg-slate-900 text-gray-800 dark:text-gray-100 overflow-hidden" onclick="event.stopPropagation()">
                    <div class="ai-modal-header flex items-center justify-between p-4 border-b border-gray-100 dark:border-gray-800">
                        <div class="flex items-center gap-2.5">
                            <div class="w-8 h-8 rounded-lg bg-blue-500/10 text-blue-600 dark:text-blue-400 flex items-center justify-center font-bold">
                                <i class="fa-solid fa-spell-check"></i>
                            </div>
                            <h3 class="font-bold text-base text-gray-900 dark:text-white">${title}</h3>
                        </div>
                        <button onclick="document.getElementById('wordCountStatsModal').classList.add('hidden')" class="text-gray-400 hover:text-gray-600 dark:hover:text-gray-200 p-1.5 rounded-lg">
                            <i class="fa-solid fa-xmark text-lg"></i>
                        </button>
                    </div>
                    <div class="p-5 space-y-3 text-sm">
                        <div class="flex justify-between items-center py-1.5 border-b border-gray-100 dark:border-gray-800/60">
                            <span class="text-gray-500 dark:text-gray-400 font-medium">${isEn ? 'Pages' : 'Páginas'}</span>
                            <span class="font-bold text-gray-900 dark:text-white text-base">${totalPages}</span>
                        </div>
                        <div class="flex justify-between items-center py-1.5 border-b border-gray-100 dark:border-gray-800/60">
                            <span class="text-gray-500 dark:text-gray-400 font-medium">${isEn ? 'Words' : 'Palavras'}</span>
                            <span class="font-bold text-blue-600 dark:text-blue-400 text-base">${words.toLocaleString()}</span>
                        </div>
                        <div class="flex justify-between items-center py-1.5 border-b border-gray-100 dark:border-gray-800/60">
                            <span class="text-gray-500 dark:text-gray-400 font-medium">${isEn ? 'Characters (with spaces)' : 'Caracteres (com espaços)'}</span>
                            <span class="font-semibold text-gray-800 dark:text-gray-200">${charsWithSpaces.toLocaleString()}</span>
                        </div>
                        <div class="flex justify-between items-center py-1.5 border-b border-gray-100 dark:border-gray-800/60">
                            <span class="text-gray-500 dark:text-gray-400 font-medium">${isEn ? 'Characters (no spaces)' : 'Caracteres (sem espaços)'}</span>
                            <span class="font-semibold text-gray-800 dark:text-gray-200">${charsNoSpaces.toLocaleString()}</span>
                        </div>
                        <div class="flex justify-between items-center py-1.5 border-b border-gray-100 dark:border-gray-800/60">
                            <span class="text-gray-500 dark:text-gray-400 font-medium">${isEn ? 'Paragraphs' : 'Parágrafos'}</span>
                            <span class="font-semibold text-gray-800 dark:text-gray-200">${paragraphs}</span>
                        </div>
                        <div class="flex justify-between items-center py-1.5">
                            <span class="text-gray-500 dark:text-gray-400 font-medium">${isEn ? 'Est. Reading Time' : 'Tempo Estimado de Leitura'}</span>
                            <span class="font-semibold text-emerald-600 dark:text-emerald-400">~${readingTimeMinutes} min</span>
                        </div>
                    </div>
                    <div class="p-3 bg-gray-50 dark:bg-slate-950/40 border-t border-gray-100 dark:border-gray-800 text-right">
                        <button onclick="document.getElementById('wordCountStatsModal').classList.add('hidden')" class="px-4 py-1.5 bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold rounded-lg shadow-sm transition-colors">
                            ${closeTxt}
                        </button>
                    </div>
                </div>
            `;
            modal.classList.remove('hidden');
        }

        function executeQuickSearch(query) {
            if (!query) return;
            if (window.find) {
                window.find(query);
            }
        }

        document.addEventListener('DOMContentLoaded', () => {
            if (localStorage.getItem('word_darkmode') === '1') {
                document.body.classList.add('dark-mode');
            }

            // Inicializa motor de paginação A4 e réguas ABNT
            if (window.WordPaginator) {
                WordPaginator.init();
            }

            // Aplica idioma ativo e sincroniza traduções
            applyWordTranslations(false);

            // Inicializa Autenticação Google e Créditos Compartilhados 4U
            if (window.GoogleAuth) {
                GoogleAuth.init();
            }

            // Inicializa gestor de tabelas e menu de contexto
            if (window.WordTableManager) {
                WordTableManager.init();
            }

            // Inicializa gestor de imagens, drag&drop, redimensionamento e quebra de texto
            if (window.WordImageManager) {
                WordImageManager.init();
            }

            // Inicializa controles tipograficos, pincel e localizar/substituir
            if (window.WordTypography) {
                WordTypography.init();
            }

            // Inicializa Assistente IA Copilot
            if (window.WordAiAssistant) {
                WordAiAssistant.init();
            }

            const savedHtml = localStorage.getItem('freeword_autosave');
            const savedAtLs = localStorage.getItem('freeword_saved_at') || '';
            const savedTitle = localStorage.getItem('freeword_title');
            const applyLoadedWordDoc = (htmlStr, titleStr) => {
                if (htmlStr && htmlStr.trim()) {
                    const firstBody = document.querySelector('.page-body-zone');
                    if (firstBody) {
                        const temp = document.createElement('div');
                        temp.innerHTML = htmlStr;
                        temp.querySelectorAll('script, link, iframe, object, embed').forEach(el => el.remove());
                        firstBody.innerHTML = temp.innerHTML;
                        if (window.WordPaginator) {
                            setTimeout(() => WordPaginator.checkPagination(), 120);
                        }
                    }
                }
                if (titleStr) {
                    document.getElementById('docTitleInput').value = titleStr;
                    document.title = `${titleStr} - WordClone Pro`;
                }
                updateWordCount();
            };

            applyLoadedWordDoc(savedHtml, savedTitle);
            if (typeof WordStorage !== 'undefined' && WordStorage.get) {
                WordStorage.get('autosave').then((idbDoc) => {
                    if (idbDoc && idbDoc.html && (!savedHtml || (idbDoc.savedAt && idbDoc.savedAt > savedAtLs))) {
                        applyLoadedWordDoc(idbDoc.html, idbDoc.title || savedTitle);
                        if (!savedHtml) setSaveBadge('idb', 'Salvo (IndexedDB)');
                    }
                }).catch(() => {});
            }
            try { document.execCommand('defaultParagraphSeparator', false, 'p'); } catch (e) {}
            setTimeout(() => updateRibbonStylesState(), 200);

            if (window.WordPro) {
                WordPro.init();
            }
            if (window.OfficeCloud && typeof OfficeCloud.autoLoadFromUrl === 'function') {
                OfficeCloud.autoLoadFromUrl('word', (doc) => {
                    if (doc && doc.data && window.WordPro) {
                        WordPro.loadCloudPayload(doc.data, doc.id);
                    }
                });
            }
        });

        document.addEventListener('keydown', (e) => {
            if (e.key === 'Escape') {
                if (document.body.classList.contains('focus-mode')) toggleFocusMode();
                if (window.WordPaginator && WordPaginator.isEditingHeaderFooter) WordPaginator.exitHeaderFooterMode();
            }
            if ((e.ctrlKey || e.metaKey) && e.key === 's') { e.preventDefault(); saveDocument(); }

            // Suporte completo a Tab e Shift+Tab para recuo de listas e texto ABNT
            if (e.key === 'Tab') {
                const sel = window.getSelection();
                if (sel && sel.rangeCount > 0) {
                    let node = sel.getRangeAt(0).startContainer;
                    if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
                    const li = node.closest('li');
                    const bodyZone = node.closest('.page-body-zone');
                    if (li && bodyZone) {
                        e.preventDefault();
                        if (e.shiftKey) {
                            formatDoc('outdent');
                        } else {
                            formatDoc('indent');
                        }
                    } else if (bodyZone) {
                        e.preventDefault();
                        document.execCommand('insertText', false, '    ');
                    }
                }
            }
        });
    </script>
</body>
</html>
