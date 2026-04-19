<?php
session_start();

// Cek autentikasi
if (!isset($_SESSION['npm']) || ($_SESSION['role'] != 'admin_msib' && $_SESSION['role'] != 'super_admin')) {
    header("Location: ../login.php");
    exit;
}

require '../config.php';
require '../assets/vendor/autoload.php'; // Load library PHPSpreadsheet

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;

// Ambil parameter status (default: Diverifikasi)
$status = $_GET['status'] ?? 'Diverifikasi';

// Buat objek Spreadsheet
$spreadsheet = new Spreadsheet();
$sheet = $spreadsheet->getActiveSheet();

// Set header
$sheet->setTitle('Data MSIB');
$headers = [
    'A1' => 'NPM',
    'B1' => 'Nama Lengkap',
    'C1' => 'Jenis Kegiatan',
    'D1' => 'Nama Mitra',
    'E1' => 'Posisi',
    'F1' => 'Status',
    'G1' => 'Tanggal Pengajuan',
    'H1' => 'Link Surat Rekomendasi'
];

// Set header row
foreach ($headers as $cell => $header) {
    $sheet->setCellValue($cell, $header);
}

// Query data
$query = "SELECT m.npm, mhs.nama_lengkap, m.jenis_kegiatan, m.nama_mitra, 
                 m.posisi, m.status, m.created_at, m.surat
          FROM msib m
          JOIN mahasiswa mhs ON m.npm = mhs.npm
          WHERE m.status = :status
          ORDER BY m.created_at DESC";

$stmt = $pdo->prepare($query);
$stmt->execute(['status' => $status]);

// Populate data
$row = 2;
while ($data = $stmt->fetch(PDO::FETCH_ASSOC)) {
    $sheet->setCellValue('A' . $row, $data['npm'])
        ->setCellValue('B' . $row, $data['nama_lengkap'])
        ->setCellValue('C' . $row, $data['jenis_kegiatan'])
        ->setCellValue('D' . $row, $data['nama_mitra'])
        ->setCellValue('E' . $row, $data['posisi'])
        ->setCellValue('F' . $row, $data['status'])
        ->setCellValue('G' . $row, $data['created_at'])
        ->setCellValue('H' . $row, $data['surat']);
    $row++;
}

// Style the header row
$styleArray = [
    'font' => [
        'bold' => true,
    ],
    'fill' => [
        'fillType' => \PhpOffice\PhpSpreadsheet\Style\Fill::FILL_SOLID,
        'startColor' => [
            'argb' => 'FFE0E0E0',
        ],
    ],
];
$sheet->getStyle('A1:H1')->applyFromArray($styleArray);

// Auto-width columns
for ($col = 'A'; $col <= 'H'; $col++) {
    $sheet->getColumnDimension($col)->setAutoSize(true);
}

// Set nama file
$filename = 'Data_MSIB_' . $status . '_' . date('Y-m-d_H-i-s') . '.xlsx';

// Set header untuk download
header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
header('Content-Disposition: attachment; filename="' . $filename . '"');

// Simpan file ke output
$writer = new Xlsx($spreadsheet);
$writer->save('php://output');
exit;
?>

<!--  -->