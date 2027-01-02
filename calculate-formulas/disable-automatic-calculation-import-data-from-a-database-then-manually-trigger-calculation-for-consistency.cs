using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsDatabaseImport
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "DatabaseImportResult.xlsx";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and disable automatic calculation
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                Console.WriteLine("Automatic calculation disabled (Manual mode).");

                // -----------------------------------------------------------------
                // 2. Retrieve data from a database into a DataTable
                // -----------------------------------------------------------------
                DataTable dataTable = new DataTable();
                try
                {
                    dataTable.Columns.Add("ProductName", typeof(string));
                    dataTable.Columns.Add("Quantity", typeof(int));
                    dataTable.Columns.Add("UnitPrice", typeof(double));

                    dataTable.Rows.Add("Apple", 10, 0.5);
                    dataTable.Rows.Add("Banana", 20, 0.3);
                    dataTable.Rows.Add("Orange", 15, 0.4);

                    Console.WriteLine($"Created sample DataTable with {dataTable.Rows.Count} rows.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error while creating sample data: {ex.Message}");
                    return;
                }

                // -----------------------------------------------------------------
                // 3. Import the DataTable into the first worksheet (manual loop)
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Write column headers
                for (int col = 0; col < dataTable.Columns.Count; col++)
                {
                    cells[0, col].PutValue(dataTable.Columns[col].ColumnName);
                }

                // Write data rows
                for (int row = 0; row < dataTable.Rows.Count; row++)
                {
                    for (int col = 0; col < dataTable.Columns.Count; col++)
                    {
                        cells[row + 1, col].PutValue(dataTable.Rows[row][col]);
                    }
                }

                Console.WriteLine("Data imported into worksheet.");

                // -----------------------------------------------------------------
                // 4. Add a calculated column (Total = Quantity * UnitPrice)
                // -----------------------------------------------------------------
                int firstDataRow = 1; // Row after header
                int lastDataRow = firstDataRow + dataTable.Rows.Count - 1;

                // Header for Total column (column D, index 3)
                cells[0, 3].PutValue("Total");

                // Apply formula to each data row
                for (int row = firstDataRow; row <= lastDataRow; row++)
                {
                    // Formula: =B(row+1) * C(row+1)
                    string formula = $"=B{row + 1}*C{row + 1}";
                    cells[row, 3].Formula = formula;
                }

                Console.WriteLine("Formula column added (Total = Quantity * UnitPrice).");

                // -----------------------------------------------------------------
                // 5. Manually trigger calculation to evaluate all formulas
                // -----------------------------------------------------------------
                try
                {
                    workbook.CalculateFormula();
                    Console.WriteLine("Manual calculation completed.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during formula calculation: {ex.Message}");
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook to disk
                // -----------------------------------------------------------------
                try
                {
                    string directory = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }

                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}