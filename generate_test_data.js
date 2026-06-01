const fs = require('fs');
const path = require('path');

// Ensure xlsx library is available
let XLSX;
try {
  XLSX = require('xlsx');
} catch (e) {
  console.log('xlsx package not found. Installing xlsx locally...');
  const execSync = require('child_process').execSync;
  execSync('npm install xlsx', { stdio: 'inherit', cwd: __dirname });
  XLSX = require('xlsx');
}

// Generate sample data
const headers = ['Student Name', 'Subject', 'Math Score', 'Science Score', 'English Score', 'Attendance %', 'Status'];
const data = [
  ['Emma Watson', 'Science', 85, 92, 88, 0.95, 'Active'],
  ['Liam Neeson', 'Arts', 78, 64, 82, 0.88, 'Active'],
  ['Olivia Wilde', 'Science', 92, 88, 95, 0.97, 'Active'],
  ['Noah Centineo', 'Commerce', 65, 58, 70, 0.81, 'Active'],
  ['Ava DuVernay', 'Arts', 88, 79, 90, 0.93, 'Active'],
  ['Oliver Stone', 'Commerce', 52, 45, 60, 0.75, 'Inactive'],
  ['Sophia Loren', 'Science', 95, 98, 92, 0.99, 'Active'],
  ['Jackson Pollock', 'Arts', 45, 50, 55, 0.68, 'Active'],
  ['Isabella Rossellini', 'Science', 81, 84, 86, 0.91, 'Active'],
  ['Lucas Hedges', 'Commerce', 72, 70, 75, 0.85, 'Active'],
  ['Mia Farrow', 'Arts', 90, 85, 93, 0.96, 'Active'],
  ['Ethan Hawke', 'Commerce', 58, 62, 65, 0.79, 'Active'],
  ['Amelia Earhart', 'Science', 89, 91, 87, 0.94, 'Active'],
  ['Alexander Hamilton', 'Commerce', 76, 73, 80, 0.89, 'Active'],
  ['Charlotte Bronte', 'Arts', 94, 89, 96, 0.98, 'Active']
];

// Create sheet
const workbook = XLSX.utils.book_new();

// Sheet 1: Student Performance
const sheetData1 = [headers, ...data];
const worksheet1 = XLSX.utils.aoa_to_sheet(sheetData1);
worksheet1['!cols'] = [
  { wch: 20 },
  { wch: 12 },
  { wch: 12 },
  { wch: 12 },
  { wch: 12 },
  { wch: 15 },
  { wch: 10 }
];
XLSX.utils.book_append_sheet(workbook, worksheet1, 'Student Performance');

// Sheet 2: Subject Statistics (different columns)
const headers2 = ['Subject', 'Average Score', 'Enrollment Count', 'Credits', 'Coordinator'];
const data2 = [
  ['Science', 87.5, 45, 4, 'Dr. Sarah Connor'],
  ['Arts', 75.2, 38, 3, 'Prof. Charles Xavier'],
  ['Commerce', 65.8, 52, 3, 'Dean Bruce Wayne'],
  ['Humanities', 82.1, 29, 3, 'Dr. Indiana Jones'],
  ['Engineering', 90.4, 60, 4, 'Prof. Tony Stark']
];
const sheetData2 = [headers2, ...data2];
const worksheet2 = XLSX.utils.aoa_to_sheet(sheetData2);
worksheet2['!cols'] = [
  { wch: 15 },
  { wch: 15 },
  { wch: 18 },
  { wch: 10 },
  { wch: 25 }
];
XLSX.utils.book_append_sheet(workbook, worksheet2, 'Subject Statistics');

// Write to file
const outputPath = path.join(__dirname, 'student_performance.xlsx');
XLSX.writeFile(workbook, outputPath);
console.log(`Successfully generated sample Excel file with multiple sheets at: ${outputPath}`);

