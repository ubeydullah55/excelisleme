<?php
require 'vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;

// TC veya VKN bulmak için fonksiyon
function extractTCorVKN($text) {
    if (!$text) return null;

    // Önce TC (11 hane) kontrolü
    if (preg_match('/\b\d{11}\b/', $text, $matches)) {
        return $matches[0]; // TC bulundu
    }

    // Eğer TC yoksa VKN (10 hane) kontrolü
    if (preg_match('/\b\d{10}\b/', $text, $matches)) {
        return $matches[0]; // VKN bulundu
    }

    return null; // Hiçbiri yok
}

if (isset($_FILES['excel'])) {

    $filePath = $_FILES['excel']['tmp_name'];

    // Excel yükle
    $spreadsheet = IOFactory::load($filePath);
    $sheet = $spreadsheet->getActiveSheet();

    $highestRow = $sheet->getHighestRow();

    // ========================
    // 1️⃣ ADIM: 5. sütunu 4. sütuna kopyala
    // ========================
    for ($row = 1; $row <= $highestRow; $row++) {
        $value = $sheet->getCell('E' . $row)->getValue();
        if (!empty($value)) {
            $sheet->setCellValue('D' . $row, $value);
        }
    }

    // ========================
    // 2️⃣ ADIM: 4. sütun boşsa, 6. sütundaki açıklamadan TC veya VKN bul ve D sütununa yaz
    // ========================
    for ($row = 1; $row <= $highestRow; $row++) {
        $colD = $sheet->getCell('D' . $row)->getValue();
        if (empty($colD)) {
            $colF = $sheet->getCell('F' . $row)->getValue(); // 6. sütun = F
            $idNumber = extractTCorVKN($colF);
            if ($idNumber) {
                $sheet->setCellValue('D' . $row, $idNumber);
            }
        }
    }

    // Yeni dosya oluştur
    $writer = IOFactory::createWriter($spreadsheet, 'Xlsx');

    $fileName = 'duzenlenmis_' . time() . '.xlsx';
    $writer->save($fileName);

    // Dosyayı indir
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
    <title>Excel İşlemleri</title>
</head>
<body style="font-family: Arial; padding:40px;">

    <h2>📊 Excel İşlemleri</h2>
    <p>1️⃣ 5. sütunu 4. sütuna kopyala</p>
    <p>2️⃣ 4. sütun boşsa 6. sütundaki açıklamadan TC veya VKN bul ve 4. sütuna yaz</p>

    <form method="post" enctype="multipart/form-data">
        <input type="file" name="excel" required>
        <br><br>
        <button type="submit">Yükle ve Düzenle</button>
    </form>

</body>
</html>