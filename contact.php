<?php
require 'vendor/autoload.php'; // Include the Composer autoload file

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;

// Create a new Spreadsheet object
$spreadsheet = new Spreadsheet();
$sheet = $spreadsheet->getActiveSheet();

// Set the header row
$sheet->setCellValue('A1', 'Full Name');
$sheet->setCellValue('B1', 'Email');
$sheet->setCellValue('C1', 'Phone');
$sheet->setCellValue('D1', 'Department');
$sheet->setCellValue('E1', 'Message');

// Sample data (you can replace this with dynamic data)
$data = [
    ['John Doe', 'john@example.com', '1234567890', 'Computer Science', 'I want to join NCC.'],
    ['Jane Smith', 'jane@example.com', '0987654321', 'Mechanical Engineering', 'I am interested in leadership.'],
];

// Add data to the spreadsheet
$row = 2; // Start from the second row
foreach ($data as $entry) {
    $sheet->setCellValue('A' . $row, $entry[0]);
    $sheet->setCellValue('B' . $row, $entry[1]);
    $sheet->setCellValue('C' . $row, $entry[2]);
    $sheet->setCellValue('D' . $row, $entry[3]);
    $sheet->setCellValue('E' . $row, $entry[4]);
    $row++;
}

// Create a writer and save the file
$writer = new Xlsx($spreadsheet);
$writer->save('submissions.xlsx'); // Save the file in the current directory

echo "Excel file created successfully!";
?>
