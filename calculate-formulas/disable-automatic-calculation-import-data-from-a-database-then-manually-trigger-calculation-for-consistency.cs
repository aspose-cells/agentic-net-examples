using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // ----- Create sample data (replace with real DB logic if needed) -----
                DataTable dataTable = new DataTable();

                // Define columns
                dataTable.Columns.Add("Id", typeof(int));
                dataTable.Columns.Add("Name", typeof(string));
                dataTable.Columns.Add("Date", typeof(DateTime));

                // Add sample rows
                dataTable.Rows.Add(1, "Alice", DateTime.Now);
                dataTable.Rows.Add(2, "Bob", DateTime.Now.AddDays(-1));
                dataTable.Rows.Add(3, "Charlie", DateTime.Now.AddDays(-2));

                // Import the DataTable into the worksheet starting at cell A1 (row 0, column 0)
                // The first row will contain column names
                try
                {
                    int currentRow = 0;

                    // Write column headers
                    for (int col = 0; col < dataTable.Columns.Count; col++)
                    {
                        sheet.Cells[currentRow, col].PutValue(dataTable.Columns[col].ColumnName);
                    }
                    currentRow++;

                    // Write data rows
                    foreach (DataRow dr in dataTable.Rows)
                    {
                        for (int col = 0; col < dataTable.Columns.Count; col++)
                        {
                            sheet.Cells[currentRow, col].PutValue(dr[col]);
                        }
                        currentRow++;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error importing DataTable: {ex.Message}");
                }

                // ----- Manually trigger calculation -----
                // Recalculate all formulas in the workbook
                workbook.CalculateFormula();

                // Save the workbook to a file
                string outputPath = "Output.xlsx";

                // Ensure the directory exists (handle case where outputPath has no directory part)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}