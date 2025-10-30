<?php
/**
 * Export Import System
 * Sistem Manajemen Barang Bukti
 * 
 * Features:
 * - Export to Excel, CSV, PDF
 * - Import from Excel, CSV
 * - Backup Database
 * - Generate Reports
 */

require_once '../config.php';
require_once '../vendor/autoload.php'; // Composer autoload

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\Writer\Csv;
use PhpOffice\PhpSpreadsheet\Style\Alignment;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Style\Border;
use Dompdf\Dompdf;
use Dompdf\Options;

// Check authentication
if (!isset($_SESSION['user_id'])) {
    http_response_code(401);
    echo json_encode(['success' => false, 'message' => 'Unauthorized']);
    exit;
}

class ExportImport {
    private $conn;
    private $user_id;
    
    public function __construct($connection, $user_id) {
        $this->conn = $connection;
        $this->user_id = $user_id;
    }
    
    /**
     * EXPORT TO EXCEL
     */
    public function exportToExcel($filters = []) {
        // Build query
        $query = "SELECT 
            bb.nomor_bb as 'No. Barang Bukti',
            bb.nama_barang as 'Nama Barang',
            bb.kategori as 'Kategori',
            bb.jumlah as 'Jumlah',
            bb.satuan as 'Satuan',
            bb.kondisi as 'Kondisi',
            bb.nilai_taksiran as 'Nilai Taksiran',
            bb.tanggal_masuk as 'Tanggal Masuk',
            bb.lokasi_penyimpanan as 'Lokasi Penyimpanan',
            bb.status as 'Status',
            bb.perkara as 'Perkara',
            bb.nomor_perkara as 'Nomor Perkara',
            bb.tersangka as 'Tersangka',
            bb.qr_code as 'QR Code',
            u.name as 'Petugas Input',
            bb.created_at as 'Tanggal Input'
        FROM barang_bukti bb
        LEFT JOIN users u ON bb.created_by = u.id
        WHERE 1=1";
        
        // Apply filters
        if (!empty($filters['status'])) {
            $status = $this->conn->real_escape_string($filters['status']);
            $query .= " AND bb.status = '$status'";
        }
        
        if (!empty($filters['kategori'])) {
            $kategori = $this->conn->real_escape_string($filters['kategori']);
            $query .= " AND bb.kategori = '$kategori'";
        }
        
        if (!empty($filters['start_date']) && !empty($filters['end_date'])) {
            $start = $this->conn->real_escape_string($filters['start_date']);
            $end = $this->conn->real_escape_string($filters['end_date']);
            $query .= " AND bb.tanggal_masuk BETWEEN '$start' AND '$end'";
        }
        
        $query .= " ORDER BY bb.created_at DESC";
        
        $result = $this->conn->query($query);
        
        if (!$result) {
            throw new Exception("Query error: " . $this->conn->error);
        }
        
        // Create spreadsheet
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        
        // Set document properties
        $spreadsheet->getProperties()
            ->setCreator("Sistem Barang Bukti")
            ->setTitle("Data Barang Bukti")
            ->setSubject("Export Data Barang Bukti")
            ->setDescription("Data barang bukti exported on " . date('Y-m-d H:i:s'));
        
        // Add title
        $sheet->mergeCells('A1:P1');
        $sheet->setCellValue('A1', 'DATA BARANG BUKTI');
        $sheet->getStyle('A1')->getFont()->setBold(true)->setSize(16);
        $sheet->getStyle('A1')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_CENTER);
        
        // Add export info
        $sheet->mergeCells('A2:P2');
        $sheet->setCellValue('A2', 'Exported on: ' . date('d-m-Y H:i:s') . ' by ' . $_SESSION['name']);
        $sheet->getStyle('A2')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_CENTER);
        
        // Add headers (row 4)
        $row = 4;
        $col = 1;
        
        // Get column names from first row
        if ($result->num_rows > 0) {
            $firstRow = $result->fetch_assoc();
            $headers = array_keys($firstRow);
            
            foreach ($headers as $header) {
                $sheet->setCellValueByColumnAndRow($col, $row, $header);
                $col++;
            }
            
            // Style headers
            $sheet->getStyle('A4:P4')->applyFromArray([
                'font' => ['bold' => true, 'color' => ['rgb' => 'FFFFFF']],
                'fill' => [
                    'fillType' => Fill::FILL_SOLID,
                    'startColor' => ['rgb' => '4472C4']
                ],
                'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER],
                'borders' => [
                    'allBorders' => ['borderStyle' => Border::BORDER_THIN]
                ]
            ]);
            
            // Add data
            $row = 5;
            
            // Reset pointer
            $result->data_seek(0);
            
            while ($data = $result->fetch_assoc()) {
                $col = 1;
                foreach ($data as $value) {
                    $sheet->setCellValueByColumnAndRow($col, $row, $value);
                    $col++;
                }
                $row++;
            }
            
            // Auto size columns
            foreach (range('A', 'P') as $columnID) {
                $sheet->getColumnDimension($columnID)->setAutoSize(true);
            }
            
            // Add borders to data
            $lastRow = $row - 1;
            $sheet->getStyle("A4:P$lastRow")->applyFromArray([
                'borders' => [
                    'allBorders' => ['borderStyle' => Border::BORDER_THIN]
                ]
            ]);
            
            // Add summary at bottom
            $row += 2;
            $sheet->setCellValue("A$row", "Total Records: " . $result->num_rows);
            $sheet->getStyle("A$row")->getFont()->setBold(true);
        }
        
        // Save to file
        $filename = 'Barang_Bukti_' . date('YmdHis') . '.xlsx';
        $filepath = '../exports/' . $filename;
        
        // Create exports directory if not exists
        if (!file_exists('../exports')) {
            mkdir('../exports', 0777, true);
        }
        
        $writer = new Xlsx($spreadsheet);
        $writer->save($filepath);
        
        // Log activity
        $this->logActivity('Export data barang bukti to Excel', 'export');
        
        return [
            'success' => true,
            'filename' => $filename,
            'filepath' => $filepath,
            'records' => $result->num_rows
        ];
    }
    
    /**
     * EXPORT TO CSV
     */
    public function exportToCSV($filters = []) {
        // Similar to Excel but simpler
        $query = "SELECT * FROM barang_bukti WHERE 1=1";
        
        // Apply filters (same as Excel)
        if (!empty($filters['status'])) {
            $status = $this->conn->real_escape_string($filters['status']);
            $query .= " AND status = '$status'";
        }
        
        $result = $this->conn->query($query);
        
        $filename = 'Barang_Bukti_' . date('YmdHis') . '.csv';
        $filepath = '../exports/' . $filename;
        
        $fp = fopen($filepath, 'w');
        
        // Add BOM for UTF-8
        fprintf($fp, chr(0xEF).chr(0xBB).chr(0xBF));
        
        // Headers
        if ($result->num_rows > 0) {
            $firstRow = $result->fetch_assoc();
            fputcsv($fp, array_keys($firstRow));
            
            // Reset pointer
            $result->data_seek(0);
            
            // Data
            while ($row = $result->fetch_assoc()) {
                fputcsv($fp, $row);
            }
        }
        
        fclose($fp);
        
        $this->logActivity('Export data to CSV', 'export');
        
        return [
            'success' => true,
            'filename' => $filename,
            'filepath' => $filepath
        ];
    }
    
    /**
     * EXPORT TO PDF
     */
    public function exportToPDF($filters = []) {
        // Get data
        $query = "SELECT 
            nomor_bb, nama_barang, kategori, kondisi, 
            tanggal_masuk, lokasi_penyimpanan, status, perkara
        FROM barang_bukti WHERE 1=1";
        
        // Apply filters
        if (!empty($filters['status'])) {
            $status = $this->conn->real_escape_string($filters['status']);
            $query .= " AND status = '$status'";
        }
        
        $query .= " ORDER BY tanggal_masuk DESC";
        $result = $this->conn->query($query);
        
        // Create HTML content
        $html = '
        <!DOCTYPE html>
        <html>
        <head>
            <meta charset="UTF-8">
            <style>
                body { font-family: Arial, sans-serif; }
                h1 { text-align: center; color: #333; }
                .info { text-align: center; margin-bottom: 20px; color: #666; }
                table { width: 100%; border-collapse: collapse; margin-top: 20px; }
                th { background-color: #4472C4; color: white; padding: 10px; text-align: left; }
                td { padding: 8px; border: 1px solid #ddd; }
                tr:nth-child(even) { background-color: #f2f2f2; }
                .footer { margin-top: 30px; text-align: center; color: #666; font-size: 12px; }
            </style>
        </head>
        <body>
            <h1>LAPORAN DATA BARANG BUKTI</h1>
            <div class="info">
                <p>Tanggal Export: ' . date('d-m-Y H:i:s') . '</p>
                <p>Dicetak oleh: ' . $_SESSION['name'] . '</p>
            </div>
            
            <table>
                <thead>
                    <tr>
                        <th>No</th>
                        <th>No. BB</th>
                        <th>Nama Barang</th>
                        <th>Kategori</th>
                        <th>Kondisi</th>
                        <th>Tanggal Masuk</th>
                        <th>Lokasi</th>
                        <th>Status</th>
                    </tr>
                </thead>
                <tbody>';
        
        $no = 1;
        while ($row = $result->fetch_assoc()) {
            $html .= '<tr>
                <td>' . $no++ . '</td>
                <td>' . htmlspecialchars($row['nomor_bb']) . '</td>
                <td>' . htmlspecialchars($row['nama_barang']) . '</td>
                <td>' . htmlspecialchars($row['kategori']) . '</td>
                <td>' . htmlspecialchars($row['kondisi']) . '</td>
                <td>' . date('d-m-Y', strtotime($row['tanggal_masuk'])) . '</td>
                <td>' . htmlspecialchars($row['lokasi_penyimpanan']) . '</td>
                <td>' . htmlspecialchars($row['status']) . '</td>
            </tr>';
        }
        
        $html .= '
                </tbody>
            </table>
            
            <div class="footer">
                <p>Total Records: ' . $result->num_rows . '</p>
                <p>Sistem Manajemen Barang Bukti - ' . date('Y') . '</p>
            </div>
        </body>
        </html>';
        
        // Create PDF
        $options = new Options();
        $options->set('isHtml5ParserEnabled', true);
        $options->set('isRemoteEnabled', true);
        
        $dompdf = new Dompdf($options);
        $dompdf->loadHtml($html);
        $dompdf->setPaper('A4', 'landscape');
        $dompdf->render();
        
        $filename = 'Laporan_Barang_Bukti_' . date('YmdHis') . '.pdf';
        $filepath = '../exports/' . $filename;
        
        file_put_contents($filepath, $dompdf->output());
        
        $this->logActivity('Export laporan to PDF', 'export');
        
        return [
            'success' => true,
            'filename' => $filename,
            'filepath' => $filepath
        ];
    }
    
    /**
     * IMPORT FROM EXCEL
     */
    public function importFromExcel($file) {
        if (!file_exists($file)) {
            throw new Exception("File not found");
        }
        
        $spreadsheet = \PhpOffice\PhpSpreadsheet\IOFactory::load($file);
        $sheet = $spreadsheet->getActiveSheet();
        $data = $sheet->toArray();
        
        // Remove header row
        array_shift($data);
        
        $success = 0;
        $errors = [];
        
        $this->conn->begin_transaction();
        
        try {
            foreach ($data as $index => $row) {
                // Skip empty rows
                if (empty(array_filter($row))) continue;
                
                // Validate and insert
                $nomor_bb = $this->conn->real_escape_string($row[0]);
                $nama_barang = $this->conn->real_escape_string($row[1]);
                $kategori = $this->conn->real_escape_string($row[2]);
                $jumlah = intval($row[3]);
                $tanggal_masuk = $row[4];
                $lokasi = $this->conn->real_escape_string($row[5]);
                $perkara = $this->conn->real_escape_string($row[6]);
                
                // Generate QR Code
                $qr_code = 'QR-' . time() . '-' . $index;
                
                $query = "INSERT INTO barang_bukti 
                    (nomor_bb, nama_barang, kategori, jumlah, tanggal_masuk, 
                    lokasi_penyimpanan, perkara, qr_code, created_by, status) 
                VALUES 
                    ('$nomor_bb', '$nama_barang', '$kategori', $jumlah, 
                    '$tanggal_masuk', '$lokasi', '$perkara', '$qr_code', 
                    {$this->user_id}, 'disimpan')";
                
                if ($this->conn->query($query)) {
                    $success++;
                    
                    // Generate QR Code image
                    require_once '../phpqrcode/qrlib.php';
                    QRcode::png($qr_code, "../qrcodes/$qr_code.png", QR_ECLEVEL_L, 10);
                } else {
                    $errors[] = "Row " . ($index + 2) . ": " . $this->conn->error;
                }
            }
            
            $this->conn->commit();
            $this->logActivity("Import $success barang bukti from Excel", 'import');
            
            return [
                'success' => true,
                'imported' => $success,
                'errors' => $errors
            ];
            
        } catch (Exception $e) {
            $this->conn->rollback();
            throw $e;
        }
    }
    
    /**
     * BACKUP DATABASE
     */
    public function backupDatabase() {
        $filename = 'backup_' . date('YmdHis') . '.sql';
        $filepath = '../backups/' . $filename;
        
        // Create backups directory if not exists
        if (!file_exists('../backups')) {
            mkdir('../backups', 0777, true);
        }
        
        // Get all tables
        $tables = [];
        $result = $this->conn->query("SHOW TABLES");
        while ($row = $result->fetch_array()) {
            $tables[] = $row[0];
        }
        
        $output = "-- Database Backup\n";
        $output .= "-- Date: " . date('Y-m-d H:i:s') . "\n";
        $output .= "-- Generated by: " . $_SESSION['name'] . "\n\n";
        
        foreach ($tables as $table) {
            // Get table structure
            $result = $this->conn->query("SHOW CREATE TABLE `$table`");
            $row = $result->fetch_row();
            
            $output .= "\n\n-- Table structure for `$table`\n\n";
            $output .= "DROP TABLE IF EXISTS `$table`;\n";
            $output .= $row[1] . ";\n\n";
            
            // Get table data
            $result = $this->conn->query("SELECT * FROM `$table`");
            
            if ($result->num_rows > 0) {
                $output .= "-- Data for table `$table`\n\n";
                
                while ($row = $result->fetch_assoc()) {
                    $output .= "INSERT INTO `$table` VALUES (";
                    $values = [];
                    foreach ($row as $value) {
                        $values[] = $value === null ? 'NULL' : "'" . $this->conn->real_escape_string($value) . "'";
                    }
                    $output .= implode(', ', $values);
                    $output .= ");\n";
                }
            }
        }
        
        file_put_contents($filepath, $output);
        
        // Log to backup_logs table
        $filesize = filesize($filepath);
        $query = "INSERT INTO backup_logs (backup_file, backup_size, backup_type, status, created_by) 
                  VALUES ('$filename', $filesize, 'manual', 'success', {$this->user_id})";
        $this->conn->query($query);
        
        $this->logActivity('Create database backup', 'backup');
        
        return [
            'success' => true,
            'filename' => $filename,
            'filepath' => $filepath,
            'size' => $filesize
        ];
    }
    
    /**
     * LOG ACTIVITY
     */
    private function logActivity($action, $module) {
        $ip = $_SERVER['REMOTE_ADDR'];
        $user_agent = $_SERVER['HTTP_USER_AGENT'];
        
        $query = "INSERT INTO activities (user_id, action, module, ip_address, user_agent) 
                  VALUES ({$this->user_id}, '$action', '$module', '$ip', '$user_agent')";
        $this->conn->query($query);
    }
}

// Handle requests
$action = $_GET['action'] ?? '';
$exporter = new ExportImport($conn, $_SESSION['user_id']);

try {
    switch ($action) {
        case 'export-excel':
            $filters = [
                'status' => $_GET['status'] ?? null,
                'kategori' => $_GET['kategori'] ?? null,
                'start_date' => $_GET['start_date'] ?? null,
                'end_date' => $_GET['end_date'] ?? null
            ];
            
            $result = $exporter->exportToExcel($filters);
            
            // Download file
            header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
            header('Content-Disposition: attachment; filename="' . $result['filename'] . '"');
            header('Cache-Control: max-age=0');
            readfile($result['filepath']);
            unlink($result['filepath']); // Delete after download
            break;
            
        case 'export-csv':
            $result = $exporter->exportToCSV($_GET);
            
            header('Content-Type: text/csv');
            header('Content-Disposition: attachment; filename="' . $result['filename'] . '"');
            readfile($result['filepath']);
            unlink($result['filepath']);
            break;
            
        case 'export-pdf':
            $result = $exporter->exportToPDF($_GET);
            
            header('Content-Type: application/pdf');
            header('Content-Disposition: attachment; filename="' . $result['filename'] . '"');
            readfile($result['filepath']);
            unlink($result['filepath']);
            break;
            
        case 'import-excel':
            if (!isset($_FILES['file'])) {
                throw new Exception("No file uploaded");
            }
            
            $tmpFile = $_FILES['file']['tmp_name'];
            $result = $exporter->importFromExcel($tmpFile);
            
            echo json_encode($result);
            break;
            
        case 'backup':
            // Only admin can backup
            if ($_SESSION['role'] != 'admin') {
                throw new Exception("Access denied");
            }
            
            $result = $exporter->backupDatabase();
            echo json_encode($result);
            break;
            
        default:
            throw new Exception("Invalid action");
    }
    
} catch (Exception $e) {
    http_response_code(500);
    echo json_encode([
        'success' => false,
        'message' => $e->getMessage()
    ]);
}
?>