using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsAudit
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file to be audited
            string excelPath = @"C:\Data\Sample.xlsx";

            // Path to the CSV file where audit entries will be written
            string csvPath = @"C:\Data\AuditLog.csv";

            try
            {
                // Verify that the source Excel file exists
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Excel file not found: {excelPath}");
                    return;
                }

                // Ensure the directory for the CSV file exists
                string csvDir = Path.GetDirectoryName(csvPath);
                if (!string.IsNullOrEmpty(csvDir) && !Directory.Exists(csvDir))
                {
                    Directory.CreateDirectory(csvDir);
                }

                // Load the workbook
                Workbook workbook = new Workbook(excelPath);

                // Prepare the CSV file with a header row
                using (StreamWriter writer = new StreamWriter(csvPath, false))
                {
                    writer.WriteLine("SheetName,CellAddress,Value,DataType");

                    // Enumerate each worksheet in the workbook
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Cells cells = sheet.Cells;
                        AsposeRange usedRange = cells.MaxDisplayRange;

                        // If there is no used range, skip the sheet
                        if (usedRange == null)
                            continue;

                        int startRow = usedRange.FirstRow;
                        int endRow = startRow + usedRange.RowCount - 1;
                        int startCol = usedRange.FirstColumn;
                        int endCol = startCol + usedRange.ColumnCount - 1;

                        // Loop through rows and columns within the used range
                        for (int row = startRow; row <= endRow; row++)
                        {
                            for (int col = startCol; col <= endCol; col++)
                            {
                                Cell cell = cells[row, col];

                                // Skip empty cells
                                if (cell.Type == CellValueType.IsNull)
                                    continue;

                                // Retrieve cell address in A1 style
                                string address = cell.Name;

                                // Retrieve cell value as string
                                string value = cell.Value?.ToString() ?? string.Empty;

                                // Retrieve the data type of the cell
                                string dataType = cell.Type.ToString();

                                // Escape commas in value by surrounding with double quotes if needed
                                string escapedValue = value.Contains(",") ? $"\"{value.Replace("\"", "\"\"")}\"" : value;

                                writer.WriteLine($"{sheet.Name},{address},{escapedValue},{dataType}");
                            }
                        }
                    }
                }

                Console.WriteLine("Audit completed. Log saved to: " + csvPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during auditing: " + ex.Message);
            }
        }
    }
}