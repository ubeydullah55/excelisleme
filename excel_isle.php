<?php
require 'vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use PhpOffice\PhpSpreadsheet\Worksheet\PageSetup;
use PhpOffice\PhpSpreadsheet\Worksheet\Margins;
use PhpOffice\PhpSpreadsheet\Style\Border;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Style\Alignment;
use PhpOffice\PhpSpreadsheet\Style\Font;





// TC veya VKN bulmak için fonksiyon
function extractTCorVKN($text)
{
    if (!$text) return null;
    if (preg_match('/\b\d{11}\b/', $text, $matches)) return $matches[0]; // TC
    if (preg_match('/\b\d{10}\b/', $text, $matches)) return $matches[0]; // VKN
    return null;
}

function extractName($text)
{
    if (!$text) return null;

    // 1️⃣ "-" sonrası isim (en sağlam senaryo)
    if (preg_match('/-\s*([A-ZÇĞİÖŞÜ\s]+)$/u', $text, $matches)) {
        return trim($matches[1]);
    }

    // 2️⃣ Metin içinde büyük harfli isim bul
    if (preg_match('/\b([A-ZÇĞİÖŞÜ]{2,}\s+[A-ZÇĞİÖŞÜ]{2,})\b/u', $text, $matches)) {
        return trim($matches[1]);
    }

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

    // 2️⃣.5️⃣ D boşsa açıklamadan İSİM çek
for ($row = 1; $row <= $highestRow; $row++) {
    $colD = $sheet->getCell('J' . $row)->getValue();

    if (empty($colD)) {
        $colF = $sheet->getCell('F' . $row)->getValue();

        $name = extractName($colF);

        if ($name) {
            $sheet->setCellValue('J' . $row, $name);
        }
    }
}

    // 3️⃣ Satırları array olarak al (tüm sütunlar + tarih korunur)
    $data = [];
    for ($row = 2; $row <= $highestRow; $row++) {
        $rowData = [];
        for ($col = 1; $col <= $highestColumnIndex; $col++) {
            $colLetter = Coordinate::stringFromColumnIndex($col);

            if ($colLetter === 'C') {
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


    // ========================
    // 4.4️⃣ BAŞLIKLARI DA YER DEĞİŞTİR (1. SATIR)
    // ========================
    $headerRow = 1;

    // E (5) ↔ J (10)
    $hE = $sheet->getCell('E' . $headerRow)->getValue();
    $hJ = $sheet->getCell('J' . $headerRow)->getValue();
    $sheet->setCellValue('E' . $headerRow, $hJ);
    $sheet->setCellValue('J' . $headerRow, $hE);

    // H (8) ↔ I (9)
    $hH = $sheet->getCell('H' . $headerRow)->getValue();
    $hI = $sheet->getCell('I' . $headerRow)->getValue();
    $sheet->setCellValue('H' . $headerRow, $hI);
    $sheet->setCellValue('I' . $headerRow, $hH);


    // 4.5️⃣ SÜTUN YER DEĞİŞTİR (E↔J ve H↔I)
    foreach ($groupedData as $bank => $rows) {
        foreach ($rows as $i => $row) {

            // E (5) ↔ J (10)
            $temp = $row['E'] ?? null;
            $row['E'] = $row['J'] ?? null;
            $row['J'] = $temp;

            // H (8) ↔ I (9)
            $temp2 = $row['H'] ?? null;
            $row['H'] = $row['I'] ?? null;
            $row['I'] = $temp2;

            $groupedData[$bank][$i] = $row;
        }
    }

    // 5️⃣ Tekrar sheet'e yaz
    $sheet->removeRow(2, $highestRow);
    $rowIndex = 2;
    foreach ($groupedData as $bankRows) {
        foreach ($bankRows as $r) {
            foreach ($r as $col => $val) {
                $sheet->setCellValue($col . $rowIndex, $val);
            }
            $rowIndex++;
        }
    }


    // ========================
    // 5.5️⃣ I sütunu ve sonrasını sil
    // ========================
    $sheet->removeColumn('I', 50); // I'dan itibaren 50 sütun sil (fazlasıyla yeterli)

    // ========================
    // 5.6️⃣ A sütununu sil
    // ========================
    $sheet->removeColumn('A', 1);

    // ========================
    // 5.7️⃣ YENİ SHEET OLUŞTUR VE VERİYİ KOPYALA (mifaten)
    // ========================
    $newSheet = new \PhpOffice\PhpSpreadsheet\Worksheet\Worksheet($spreadsheet, 'mifaten');
    $spreadsheet->addSheet($newSheet);

    // Güncel sütun sayısını tekrar al (çünkü sildik)
    $newHighestColumn = $sheet->getHighestColumn();
    $newHighestColumnIndex = Coordinate::columnIndexFromString($newHighestColumn);
    $newHighestRow = $sheet->getHighestRow();

    // Tüm veriyi kopyala (başlık dahil)
    for ($row = 1; $row <= $newHighestRow; $row++) {
        for ($col = 1; $col <= $newHighestColumnIndex; $col++) {
            $colLetter = Coordinate::stringFromColumnIndex($col);
            $val = $sheet->getCell($colLetter . $row)->getValue();
            $newSheet->setCellValue($colLetter . $row, $val);
        }
    }


    // ========================
    // 5.8️⃣ mifaten sayfasında F sütunu < 0 olan satırları sil
    // ========================
    $mfHighestRow = $newSheet->getHighestRow();
    for ($row = $mfHighestRow; $row >= 2; $row--) { // 1.satır başlık olduğu için 2’den başlıyoruz
        $fVal = $newSheet->getCell('F' . $row)->getValue();
        if (is_numeric($fVal) && $fVal < 0) {
            $newSheet->removeRow($row, 1);
        }
    }



    // ========================
    // 5.9️⃣ mifaten sayfasında H sütununu B,D,C,F ile birleştir (formül olarak)
    $mfHighestRow = $newSheet->getHighestRow(); // güncel satır sayısı
    for ($row = 2; $row <= $mfHighestRow; $row++) { // başlık 1.satırda olduğu için 2'den başlıyoruz
        // Formül: =B2&","&A2&","&D2&","&C2&","&F2
        $formula = '=B' . $row . '&","&A' . $row . '&","&D' . $row . '&","&C' . $row . '&","&F' . $row;
        $newSheet->setCellValue('H' . $row, $formula);
    }



    // ========================
    // 7️⃣ Yeni sheet oluştur: karizmahakan ve NetEkstre verilerini kopyala
    // ========================
    $sourceSheet = $spreadsheet->getSheetByName('NetEkstre'); // Orijinal sayfa
    if ($sourceSheet) {
        $newSheet2 = new \PhpOffice\PhpSpreadsheet\Worksheet\Worksheet($spreadsheet, 'karizmahakan');
        $spreadsheet->addSheet($newSheet2);

        $sourceHighestRow = $sourceSheet->getHighestRow();
        $sourceHighestColumn = $sourceSheet->getHighestColumn();
        $sourceHighestColumnIndex = Coordinate::columnIndexFromString($sourceHighestColumn);

        // Tüm veriyi kopyala (başlık dahil)
        for ($row = 1; $row <= $sourceHighestRow; $row++) {
            for ($col = 1; $col <= $sourceHighestColumnIndex; $col++) {
                $colLetter = Coordinate::stringFromColumnIndex($col);
                $val = $sourceSheet->getCell($colLetter . $row)->getValue();
                $newSheet2->setCellValue($colLetter . $row, $val);
            }
        }
    }


    // Karizmahakan sayfası
    $khSheet = $spreadsheet->getSheetByName('karizmahakan');

    // 5. sütundan sonra 3 boş sütun ekle
    // insertNewColumnBefore($column, $numColumns) kullanıyoruz
    // 5. sütun E, yani E'den önce değil, E'den sonra yani F sütununa eklemeliyiz
    $khSheet->insertNewColumnBefore('F', 3);

    // Karizmahakan sayfasına boş satır ekle
    $khSheet->insertNewRowBefore(1, 1); // 1. satırdan önce 1 satır ekle



    // Kullanıcının girdiği fiyatları al
    $price24 = $_POST['input24'] ?? '';
    $price22 = $_POST['input22'] ?? '';
    $price14 = $_POST['input14'] ?? '';

    // Karizmahakan sayfasına 1. satırı ayarla
    $khSheet->setCellValue('E1', 'FİYAT S'); // E sütunu başlık
    $khSheet->setCellValue('F1', $price24);   // F sütunu 24 ayar
    $khSheet->setCellValue('G1', $price22);   // G sütunu 22 ayar
    $khSheet->setCellValue('H1', $price14);   // H sütunu 14 ayar
    // Kullanıcının girdiği alış fiyatı
    $alisBuy = $_POST['alis_buy'] ?? '';

    // 1. satır başlığı
    $khSheet->setCellValue('I1', 'Alış Fiyatı');
    $khSheet->setCellValue('J1', $alisBuy);

    // Kullanıcının girdiği alış fiyatı son


    $khHighestRow = $khSheet->getHighestRow();

    $khHighestRow = $khSheet->getHighestRow();

    for ($row = 3; $row <= $khHighestRow; $row++) {
        // F sütunu formülü
        $khSheet->setCellValue('F' . $row, '=IF(I' . $row . '<0, I' . $row . '/$J$1, I' . $row . '/$F$1)');
        $khSheet->getStyle('F' . $row)->getNumberFormat()->setFormatCode('#,##0.00');

        // G sütunu formülü
        $khSheet->setCellValue('G' . $row, '=IF(I' . $row . '<0, I' . $row . '/$J$1, I' . $row . '/$G$1)');
        $khSheet->getStyle('G' . $row)->getNumberFormat()->setFormatCode('#,##0.00');

        // H sütunu formülü
        $khSheet->setCellValue('H' . $row, '=IF(I' . $row . '<0, I' . $row . '/$J$1, I' . $row . '/$H$1)');
        $khSheet->getStyle('H' . $row)->getNumberFormat()->setFormatCode('#,##0.00');
    }






    //------------------------BANKA İSİMLERİNE GÖRE AYRI SAYFALAR OLUŞTURMA VE VERİLERİ TAŞIMA------------------------

    // 1. A sütunu 3.satırdan başla
    $khHighestRow = $khSheet->getHighestRow();
    $previousBank = null;

    // Yeni sheet için sayaç
    $bankSheetCount = 1;

    for ($row = 3; $row <= $khHighestRow; $row++) {
        $currentBank = $khSheet->getCell('A' . $row)->getValue();

        if ($previousBank !== null && $currentBank !== $previousBank) {
            // Banka değişti → yeni sheet oluştur
            $newSheetName = $currentBank . '_' . $bankSheetCount;
            $newSheet = new \PhpOffice\PhpSpreadsheet\Worksheet\Worksheet($spreadsheet, $newSheetName);
            $spreadsheet->addSheet($newSheet);
            $bankSheetCount++;

            // Sayfa ayarları: A4 yatay, margin neredeyse sıfır
            $newSheet->getPageSetup()->setOrientation(PageSetup::ORIENTATION_LANDSCAPE);
            $newSheet->getPageSetup()->setPaperSize(PageSetup::PAPERSIZE_A4);
            $margins = $newSheet->getPageMargins();
            $margins->setTop(0.1);
            $margins->setBottom(0.1);
            $margins->setLeft(0.1);
            $margins->setRight(0.1);
            $margins->setHeader(0);
            $margins->setFooter(0);

            // Yatayda 1 sayfaya sığdır
            $newSheet->getPageSetup()->setFitToWidth(1);
            // Dikeyde sınırlama yok → satır yükseklikleri korunacak
            $newSheet->getPageSetup()->setFitToHeight(0);


            // ========================
            // ÜST VE ALT BİLGİ EKLEME
            // ========================

            // Formdan radio buton değerini al
            $headerText = ($_POST['type'] ?? 'kiymetli') === 'kiymetli' ? 'Kıymetli' : 'Rafineri';

            // ÜST BİLGİ → ortada formdan gelen değer
            $newSheet->getHeaderFooter()->setOddHeader('&C ' . $headerText);
            $newSheet->getHeaderFooter()->setEvenHeader('&C ' . $headerText); // çift sayfa için
            // ÜST MARGIN → veri çakışmaması için artır
            $margins->setTop(0.5); // default 0.1 idi, biraz yukarı çekiyoruz

            // ALT BİLGİ → sayfa numarası
            $newSheet->getHeaderFooter()->setOddFooter('&C Sayfa &P / &N');
            $newSheet->getHeaderFooter()->setEvenFooter('&C Sayfa &P / &N');


            // Başlıkları 1. ve 2. satırdan kopyala
            for ($hRow = 1; $hRow <= 2; $hRow++) {
                $highestColumn = $khSheet->getHighestColumn();
                $highestColumnIndex = Coordinate::columnIndexFromString($highestColumn);
                for ($col = 1; $col <= $highestColumnIndex; $col++) {
                    $colLetter = Coordinate::stringFromColumnIndex($col);
                    $val = $khSheet->getCell($colLetter . $hRow)->getValue();
                    $newSheet->setCellValue($colLetter . $hRow, $val);

                    // Kullanıcının girdiği alış fiyatı
                    $alisBuy = $_POST['alis_buy'] ?? '';

                    // 1. satır başlığı
                    $newSheet->setCellValue('I1', 'Alış Fiyatı');
                    $newSheet->setCellValue('J1', $alisBuy);

                    // Kullanıcının girdiği alış fiyatı son
                    // Başlıkları kalın yap
                    $newSheet->getStyle($colLetter . $hRow)->getFont()->setBold(true);

                    // Kenarlık ekle
                    $newSheet->getStyle($colLetter . $hRow)->getBorders()->getAllBorders()->setBorderStyle(Border::BORDER_THIN);
                }
            }

            // Yeni bankanın verilerini baştan alıp yeni sheet'e taşı
            $currentRow = 3;
            while ($row <= $khHighestRow && $khSheet->getCell('A' . $row)->getValue() === $currentBank) {
                $highestColumn = $khSheet->getHighestColumn();
                $highestColumnIndex = Coordinate::columnIndexFromString($highestColumn);

                for ($col = 1; $col <= $highestColumnIndex; $col++) {
                    $colLetter = Coordinate::stringFromColumnIndex($col);
                    $val = $khSheet->getCell($colLetter . $row)->getValue();
                    $newSheet->setCellValue($colLetter . $currentRow, $val);

                    // Hizalama ayarı
                    if (in_array($colLetter, ['F', 'G', 'H', 'I', 'J'])) {
                        $newSheet->getStyle($colLetter . $currentRow)
                            ->getAlignment()
                            ->setHorizontal(Alignment::HORIZONTAL_RIGHT);
                    } else {
                        $newSheet->getStyle($colLetter . $currentRow)
                            ->getAlignment()
                            ->setHorizontal(Alignment::HORIZONTAL_LEFT);
                    }

                    // Dikey hizalama her zaman ortada
                    $newSheet->getStyle($colLetter . $currentRow)
                        ->getAlignment()
                        ->setVertical(Alignment::VERTICAL_CENTER);
                    // Yeni bankanın verilerini baştan alıp yeni sheet'e taşı bitiş


                    // Kenarlık ekle
                    $newSheet->getStyle($colLetter . $currentRow)->getBorders()->getAllBorders()->setBorderStyle(Border::BORDER_THIN);

                    // Satır yüksekliğini artır (özellikle açıklama alanı için)
                    $newSheet->getRowDimension($currentRow)->setRowHeight(42);
                }

                // ⚡ Formülleri de ekle (F/G/H sütunları)
                foreach (['F' => 'F', 'G' => 'G', 'H' => 'H'] as $colLetter => $priceCol) {
                    if ($khSheet->getCell($colLetter . $row)->getValue() !== null) {
                        $newSheet->setCellValue(
                            $colLetter . $currentRow,
                            '=IF(I' . $currentRow . '<0, I' . $currentRow . '/$J$1, I' . $currentRow . '/$' . $colLetter . '$1)'
                        );
                        $newSheet->getStyle($colLetter . $currentRow)
                            ->getNumberFormat()
                            ->setFormatCode('#,##0.00');
                    }
                }

                $currentRow++;
                $row++;





                // I sütunu
                $newSheet->getStyle('I3:I' . ($currentRow - 1))
                    ->getNumberFormat()
                    ->setFormatCode('#,##0.00'); // bu Excel’de binlik ayırıcıyı nokta yapar

                // J sütunu
                $newSheet->getStyle('J3:J' . ($currentRow - 1))
                    ->getNumberFormat()
                    ->setFormatCode('#,##0.00');
            }
            /*
        // Kolon genişliklerini en uzun veri boyuna göre ayarla, boşluk bırakma
        for ($col = 1; $col <= $highestColumnIndex; $col++) {
            $colLetter = Coordinate::stringFromColumnIndex($col);
            $maxLength = 0;
            for ($r = 1; $r < $currentRow; $r++) {
                $cellValue = $newSheet->getCell($colLetter . $r)->getCalculatedValue();
                $length = strlen($cellValue);
                if ($length > $maxLength) $maxLength = $length;
            }
            // minimum 5 karakter olacak şekilde genişlik ver
            $newSheet->getColumnDimension($colLetter)->setWidth(max($maxLength + 2, 5));
        }
*/
            // 🔥 Kolon genişlikleri
            // TÜM SÜTUNLARI SABİTLE
            $newSheet->getColumnDimension('A')->setWidth(20); // Banka
            $newSheet->getColumnDimension('B')->setWidth(25); // Tarih
            $newSheet->getColumnDimension('C')->setWidth(21); // tc
            $newSheet->getColumnDimension('D')->setWidth(38); // Ad Soyad
            $newSheet->getColumnDimension('E')->setWidth(100); // Açıklama
            $newSheet->getColumnDimension('F')->setWidth(14); //24
            $newSheet->getColumnDimension('G')->setWidth(14); //22
            $newSheet->getColumnDimension('H')->setWidth(14); //14
            $newSheet->getColumnDimension('I')->setWidth(19); //işlem tutarı
            $newSheet->getColumnDimension('J')->setWidth(22); //bakiye


            // ========================
            // FONT AYARLARI (16 + BOLD)
            // ========================
            $lastColumnLetter = Coordinate::stringFromColumnIndex($highestColumnIndex);

            $newSheet->getStyle('A1:' . $lastColumnLetter . ($currentRow - 1))
                ->getFont()
                ->setSize(16)
                ->setBold(true);




            $row--; // Döngü sonunda bir satır geri al, for loop için
        }

        $previousBank = $currentBank;
    }




    //------------------------BANKA İSİMLERİNE GÖRE AYRI SAYFALAR OLUŞTURMA VE VERİLERİ TAŞIMA------------------------



    // 6️⃣ Yeni dosya oluştur ve indir
    $writer = IOFactory::createWriter($spreadsheet, 'Xlsx');
    $fileName = 'duzenlenmis_' . time() . '.xlsx';
    $writer->save($fileName);

    header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    header('Content-Disposition: attachment; filename="' . $fileName . '"');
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
    <style>
        body {
            font-family: Arial, sans-serif;
            background-color: #f4f4f4;
            padding: 30px;
        }

        h2 {
            text-align: center;
            margin-bottom: 30px;
            color: #333;
        }

        form {
            background-color: #fff;
            padding: 25px;
            border-radius: 10px;
            max-width: 600px;
            margin: 0 auto;
            box-shadow: 0 0 15px rgba(0, 0, 0, 0.1);
        }

        .form-group {
            display: flex;
            flex-wrap: wrap;
            margin-bottom: 15px;
            align-items: center;
        }

        .form-group label {
            flex: 0 0 100px;
            margin-right: 10px;
            font-weight: bold;
        }

        .form-group input[type="number"],
        .form-group input[type="file"] {
            flex: 1;
            padding: 7px 10px;
            border-radius: 5px;
            border: 1px solid #ccc;
        }

        .section-title {
            font-weight: bold;
            margin-top: 20px;
            margin-bottom: 10px;
            border-bottom: 1px solid #ccc;
            padding-bottom: 5px;
        }

        .radio-group {
            margin-bottom: 15px;
        }

        .radio-group label {
            margin-right: 20px;
            font-weight: normal;
        }

        button {
            display: block;
            width: 100%;
            padding: 10px;
            background-color: #007bff;
            color: white;
            font-size: 16px;
            border: none;
            border-radius: 7px;
            cursor: pointer;
            margin-top: 10px;
        }

        button:hover {
            background-color: #0056b3;
        }
    </style>
</head>

<body>
    <h2>Excel Dosyanı Yükle ve Düzenle</h2>
    <form method="post" enctype="multipart/form-data">
        <!-- Radio Butonlar -->
        <div class="radio-group">
            <label>
                <input type="radio" name="type" value="kiymetli" checked> Kıymetli
            </label>
            <label>
                <input type="radio" name="type" value="rafineri"> Rafineri
            </label>
        </div>

        <!-- Satış Alanları -->
        <div class="section-title">Satış</div>
        <div class="form-group">
            <label>24 Ayar:</label>
            <input type="number" name="input24" required>
        </div>
        <div class="form-group">
            <label>22 Ayar:</label>
            <input type="number" name="input22" required>
        </div>
        <div class="form-group">
            <label>14 Ayar:</label>
            <input type="number" name="input14" required>
        </div>

        <!-- Alış Alanları -->
        <div class="section-title">Alış</div>
        <div class="form-group">
            <label>Alış Fiyatı:</label>
            <input type="number" name="alis_buy" required>
        </div>

        <!-- Excel Dosya Yükleme -->
        <div class="form-group">
            <label>Excel Dosya:</label>
            <input type="file" name="excel" accept=".xlsx,.xls" required>
        </div>

        <button type="submit">Dosyayı Düzenle ve İndir</button>
    </form>
</body>

</html>