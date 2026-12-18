<?php
header('Content-Type: application/json; charset=utf-8');
$_fouruOrigin = $_SERVER['HTTP_ORIGIN'] ?? ''; if ($_fouruOrigin !== '' && (in_array($_fouruOrigin, ['https://4u.ia.br','https://www.4u.ia.br'], true) || str_starts_with($_fouruOrigin, 'chrome-extension://') || str_starts_with($_fouruOrigin, 'http://localhost') || str_starts_with($_fouruOrigin, 'http://127.0.0.1'))) { header('Access-Control-Allow-Origin: ' . $_fouruOrigin); header('Vary: Origin'); }

$uploaded = $_FILES['excelfile'] ?? $_FILES['file'] ?? null;

if ($_SERVER['REQUEST_METHOD'] === 'POST' && $uploaded) {
    $file = $uploaded;
    $ext = strtolower(pathinfo($file['name'], PATHINFO_EXTENSION));

    if ($file['error'] !== UPLOAD_ERR_OK) {
        echo json_encode(['success' => false, 'error' => 'Falha no upload do arquivo. Código: ' . $file['error']]);
        exit;
    }

    $tmpBase = sys_get_temp_dir() . '/sheet_' . uniqid();
    $tmpIn = $tmpBase . '.' . $ext;
    $outDir = sys_get_temp_dir();
    $expectedOut = $outDir . '/' . pathinfo($tmpIn, PATHINFO_FILENAME) . '.xlsx';

    if (!move_uploaded_file($file['tmp_name'], $tmpIn)) {
        copy($file['tmp_name'], $tmpIn);
    }

    // Run libreoffice headless conversion to xlsx
    $cmd = 'libreoffice --headless --convert-to xlsx ' . escapeshellarg($tmpIn) . ' --outdir ' . escapeshellarg($outDir) . ' 2>&1';
    $output = [];
    $retCode = 0;
    exec($cmd, $output, $retCode);

    if (file_exists($expectedOut) && filesize($expectedOut) > 0) {
        $xlsxBytes = file_get_contents($expectedOut);
        $base64Data = base64_encode($xlsxBytes);
        @unlink($tmpIn);
        @unlink($expectedOut);

        echo json_encode([
            'success' => true,
            'name' => pathinfo($file['name'], PATHINFO_FILENAME) . '.xlsx',
            'data' => $base64Data,
            'size' => strlen($xlsxBytes)
        ]);
        exit;
    }

    @unlink($tmpIn);
    @unlink($expectedOut);

    echo json_encode(['success' => false, 'error' => 'Não foi possível converter a planilha para XLSX.']);
    exit;
}

echo json_encode(['status' => 'Excel Spreadsheet Converter Ready']);
