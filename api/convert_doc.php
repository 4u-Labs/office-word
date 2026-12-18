<?php
header('Content-Type: application/json; charset=utf-8');
$_fouruOrigin = $_SERVER['HTTP_ORIGIN'] ?? ''; if ($_fouruOrigin !== '' && (in_array($_fouruOrigin, ['https://4u.ia.br','https://www.4u.ia.br'], true) || str_starts_with($_fouruOrigin, 'chrome-extension://') || str_starts_with($_fouruOrigin, 'http://localhost') || str_starts_with($_fouruOrigin, 'http://127.0.0.1'))) { header('Access-Control-Allow-Origin: ' . $_fouruOrigin); header('Vary: Origin'); }

$uploaded = $_FILES['docfile'] ?? $_FILES['file'] ?? null;

if ($_SERVER['REQUEST_METHOD'] === 'POST' && $uploaded) {
    $file = $uploaded;
    $ext = strtolower(pathinfo($file['name'], PATHINFO_EXTENSION));

    if ($file['error'] !== UPLOAD_ERR_OK) {
        echo json_encode(['success' => false, 'error' => 'Falha no upload do arquivo. Código: ' . $file['error']]);
        exit;
    }

    $tmpBase = sys_get_temp_dir() . '/doc_' . uniqid();
    $tmpIn = $tmpBase . '.' . $ext;
    $outDir = sys_get_temp_dir();
    $expectedOut = $outDir . '/' . pathinfo($tmpIn, PATHINFO_FILENAME) . '.docx';

    if (!move_uploaded_file($file['tmp_name'], $tmpIn)) {
        copy($file['tmp_name'], $tmpIn);
    }

    // Run libreoffice headless conversion to docx
    $inFilter = '';
    if ($ext === 'pdf') {
        $inFilter = '--infilter="writer_pdf_import" ';
    }
    $cmd = 'libreoffice --headless ' . $inFilter . '--convert-to docx ' . escapeshellarg($tmpIn) . ' --outdir ' . escapeshellarg($outDir) . ' 2>&1';
    $output = [];
    $retCode = 0;
    exec($cmd, $output, $retCode);

    if (file_exists($expectedOut) && filesize($expectedOut) > 0) {
        $docxBytes = file_get_contents($expectedOut);
        $base64Data = base64_encode($docxBytes);
        @unlink($tmpIn);
        @unlink($expectedOut);

        echo json_encode([
            'success' => true,
            'name' => pathinfo($file['name'], PATHINFO_FILENAME) . '.docx',
            'data' => $base64Data,
            'size' => strlen($docxBytes)
        ]);
        exit;
    }

    @unlink($tmpIn);
    @unlink($expectedOut);

    http_response_code(503);
    echo json_encode([
        'success' => false,
        'error' => 'Conversão via LibreOffice indisponível neste servidor local.'
    ]);
    exit;
    exit;
}

echo json_encode(['status' => 'Word Document Converter Ready']);
