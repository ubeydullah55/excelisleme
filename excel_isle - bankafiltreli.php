<?php
require 'vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;

// TC veya VKN bulmak için fonksiyon
function extractTCorVKN($text) {
    if (!$text) return null;
    if (preg_match('/\b\d{11}\b/', $text, $matches)) return $matches[0]; // TC
    if (preg_match('/\b\d{10}\b/', $text, $matches)) return $matches[0]; // VKN
    return null;
}

if (isset($_FILES['excel'])) {

    $filePath = $_FILES['excel']['tmp_name'];
    $spreadsheet = IOFactory::load($filePath);
    $sheet = $spreadsheet->getActiveSheet();
    $highestRow = $sheet->getHighestRow();
    $highestColumnIndex = Coordinate::columnIndexFromString($sheet->getHighestColumn());

    // 1️⃣ 5. sütunu 4. sütuna kopyala
    for ($row = 1; $row <= $highestRow; $row++) {
        $value = $sheet->getCell('E' . $row)->getValue();
        if (!empty($value)) $sheet->setCellValue('D' . $row, $value);
    }

    // 2️⃣ 4. sütun boşsa, 6. sütundaki açıklamadan TC veya VKN bul ve D sütununa yaz
    for ($row = 1; $row <= $highestRow; $row++) {
        $colD = $sheet->getCell('D' . $row)->getValue();
        if (empty($colD)) {
            $colF = $sheet->getCell('F' . $row)->getValue();
            $idNumber = extractTCorVKN($colF);
            if ($idNumber) $sheet->setCellValue('D' . $row, $idNumber);
        }
    }

    // 3️⃣ Satırları array olarak al (TÜM SÜTUNLAR güvenli, tarih C sütunu korunuyor)
    $data = [];
    for ($row = 2; $row <= $highestRow; $row++) {
        $rowData = [];
        for ($col = 1; $col <= $highestColumnIndex; $col++) {
            $colLetter = Coordinate::stringFromColumnIndex($col);
            
            if ($colLetter === 'C') {
                // C sütunu tarih ise formatlı al
                $val = $sheet->getCell($colLetter . $row)->getFormattedValue();
            } else {
                $val = $sheet->getCell($colLetter . $row)->getValue();
            }

            $rowData[$colLetter] = $val;
        }
        $data[] = $rowData;
    }

    // 4️⃣ Bankaya göre grupla
    $groupedData = [];
    foreach ($data as $row) {
        $bank = $row['B'] ?? 'Banka Yok';
        if (!isset($groupedData[$bank])) $groupedData[$bank] = [];
        $groupedData[$bank][] = $row;
    }

    // 5️⃣ Tekrar sheet'e yaz
    $sheet->removeRow(2, $highestRow); // eski veriyi sil
    $rowIndex = 2;
    foreach ($groupedData as $bankRows) {
        foreach ($bankRows as $r) {
            foreach ($r as $col => $val) {
                $sheet->setCellValue($col . $rowIndex, $val);
            }
            $rowIndex++;
        }
    }

    // 6️⃣ Yeni dosya oluştur ve indir
    $writer = IOFactory::createWriter($spreadsheet, 'Xlsx');
    $fileName = 'duzenlenmis_' . time() . '.xlsx';
    $writer->save($fileName);

    header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    header('Content-Disposition: attachment; filename="'.$fileName.'"');
    readfile($fileName);
    unlink($fileName);
    exit;
}
?>

<!DOCTYPE html>
<html lang="tr">
<head>
    <meta charset="UTF-8">
    <title>Excel Düzenleyici</title>
</head>
<body>
    <h2>Excel Dosyanı Yükle ve Düzenle</h2>
    <form method="post" enctype="multipart/form-data">
        <input type="file" name="excel" accept=".xlsx,.xls" required>
        <button type="submit">Dosyayı Düzenle ve İndir</button>
    </form>
</body>
</html>