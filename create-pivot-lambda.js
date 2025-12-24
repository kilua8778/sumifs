const ExcelJS = require('exceljs');

async function createPivotLambdaExcel() {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Sheet1');

  // Add headers in row 1
  worksheet.getCell('A1').value = 'Ten';
  worksheet.getCell('B1').value = 'Loai';
  worksheet.getCell('C1').value = 'so';

  // Add data rows (A2:C13)
  const data = [
    // Row 2-5: Ten=A
    ['A', 1, 123],
    ['A', 2, 234],
    ['A', 3, 345],
    ['A', 4, 543],
    // Row 6-9: Ten=B
    ['B', 1, 'ccc'],
    ['B', 2, 'aaa'],
    ['B', 3, 'qqq'],
    ['B', 4, 'eee'],
    // Row 10-13: Ten=C
    ['C', 1, '1a'],
    ['C', 2, '2a'],
    ['C', 3, '3a'],
    ['C', 4, '4a']
  ];

  // Insert data starting from row 2
  data.forEach((row, index) => {
    const rowNumber = index + 2;
    worksheet.getCell(`A${rowNumber}`).value = row[0];
    worksheet.getCell(`B${rowNumber}`).value = row[1];
    worksheet.getCell(`C${rowNumber}`).value = row[2];
  });

  // Add the LAMBDA pivot formula in E1
  const formula = '=LET(d,A2:C13, r,UNIQUE(FILTER(d,,1)), c,UNIQUE(FILTER(d,,2)), HSTACK(VSTACK("Ten",r), TRANSPOSE(VSTACK(TRANSPOSE(c), MAKEARRAY(ROWS(r), ROWS(c), LAMBDA(i,j, SUMIFS(FILTER(d,,3), FILTER(d,,1), INDEX(r,i), FILTER(d,,2), INDEX(c,j))))))))';
  
  worksheet.getCell('E1').value = { formula: formula };

  // Save the workbook
  await workbook.xlsx.writeFile('pivot_lambda.xlsx');
  console.log('Excel file created successfully: pivot_lambda.xlsx');
}

createPivotLambdaExcel().catch(err => {
  console.error('Error creating Excel file:', err);
  process.exit(1);
});
