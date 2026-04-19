<?php
session_start();

// Cek autentikasi
if (!isset($_SESSION['npm']) || !in_array($_SESSION['role'], ['admin_sidang', 'super_admin'])) {
    header("Location: ../login.php");
    exit;
}

require '../config.php';
require '../assets/vendor/autoload.php'; // Load library PHPSpreadsheet

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Style\Border;
use PhpOffice\PhpSpreadsheet\Style\Alignment;
use PhpOffice\PhpSpreadsheet\Style\Font;

// Ambil parameter status (default: diverifikasi)
$status = $_GET['status'] ?? 'diverifikasi';

// Buat objek Spreadsheet
$spreadsheet = new Spreadsheet();
$sheets = ['Sidang' => 'sidang', 'Kompre' => 'kompre'];

foreach ($sheets as $sheetName => $type) {
    $sheet = $spreadsheet->createSheet();
    $sheet->setTitle($sheetName);

    // Style untuk header
    $headerStyle = [
        'font' => [
            'bold' => true,
            'color' => ['rgb' => 'FFFFFF']
        ],
        'fill' => [
            'fillType' => Fill::FILL_SOLID,
            'startColor' => ['rgb' => '4472C4']
        ],
        'alignment' => [
            'horizontal' => Alignment::HORIZONTAL_CENTER,
            'vertical' => Alignment::VERTICAL_CENTER
        ],
        'borders' => [
            'allBorders' => [
                'borderStyle' => Border::BORDER_THIN,
                'color' => ['rgb' => '000000']
            ]
        ]
    ];

    // Hitung total data
    $countQuery = "SELECT COUNT(*) as total FROM $type WHERE status = :status";
    $countStmt = $pdo->prepare($countQuery);
    $countStmt->execute(['status' => $status]);
    $totalCount = $countStmt->fetch(PDO::FETCH_ASSOC)['total'];

    // Set header dengan styling
    $sheet->setCellValue('A1', 'NPM')
        ->setCellValue('B1', 'Nama Lengkap')
        ->setCellValue('C1', 'Status')
        ->setCellValue('D1', 'Tanggal Submit');

    // Terapkan styling header
    $sheet->getStyle('A1:D1')->applyFromArray($headerStyle);

    // Atur lebar kolom
    $sheet->getColumnDimension('A')->setWidth(15);
    $sheet->getColumnDimension('B')->setWidth(30);
    $sheet->getColumnDimension('C')->setWidth(20);
    $sheet->getColumnDimension('D')->setWidth(20);

    // Query data
    $query = "SELECT m.npm, m.nama_lengkap, s.status, s.created_at 
              FROM mahasiswa m 
              JOIN $type s ON m.npm = s.npm 
              WHERE s.status = :status 
              ORDER BY s.created_at DESC";

    $stmt = $pdo->prepare($query);
    $stmt->execute(['status' => $status]);

    $rowNum = 2; // Mulai dari baris kedua untuk data
    while ($row = $stmt->fetch(PDO::FETCH_ASSOC)) {
        $sheet->setCellValue("A$rowNum", $row['npm'])
            ->setCellValue("B$rowNum", $row['nama_lengkap'])
            ->setCellValue("C$rowNum", $row['status'])
            ->setCellValue("D$rowNum", $row['created_at']);

        // Alternatif warna baris untuk readability
        if ($rowNum % 2 == 0) {
            $sheet->getStyle("A$rowNum:D$rowNum")->getFill()
                ->setFillType(Fill::FILL_SOLID)
                ->getStartColor()->setARGB('F0F0F0');
        }

        $rowNum++;
    }

    // Styling data
    $sheet->getStyle("A2:D" . ($rowNum - 1))->applyFromArray([
        'alignment' => [
            'vertical' => Alignment::VERTICAL_CENTER
        ],
        'borders' => [
            'allBorders' => [
                'borderStyle' => Border::BORDER_THIN,
                'color' => ['rgb' => '000000']
            ]
        ]
    ]);

    // Tambahkan total di baris terakhir dengan styling berbeda
    $sheet->setCellValue('A' . $rowNum, 'Total ' . $sheetName)
        ->setCellValue('B' . $rowNum, $totalCount);

    $sheet->getStyle('A' . $rowNum . ':B' . $rowNum)->applyFromArray([
        'font' => [
            'bold' => true
        ],
        'fill' => [
            'fillType' => Fill::FILL_SOLID,
            'startColor' => ['rgb' => 'E6E6E6']
        ]
    ]);
}

// Hapus sheet default yang kosong
$spreadsheet->removeSheetByIndex(0);

// Set nama file
$filename = 'Data_Sidang_Kompre_' . date('Y-m-d_H-i-s') . '.xlsx';

// Set header untuk download
header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
header('Content-Disposition: attachment; filename="' . $filename . '"');

// Simpan file ke output
$writer = new Xlsx($spreadsheet);
$writer->save('php://output');
exit;
?>

<!--  -->