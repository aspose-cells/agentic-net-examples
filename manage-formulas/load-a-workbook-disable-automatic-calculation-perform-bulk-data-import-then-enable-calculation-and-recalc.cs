using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace BulkImportExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the input and output workbooks.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file is present.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Load the workbook.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath);

                // -----------------------------------------------------------------
                // 2. Perform bulk data import.
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];

                // Create a DataTable with a large number of rows for bulk import.
                DataTable dataTable = new DataTable("BulkData");
                dataTable.Columns.Add("ID", typeof(int));
                dataTable.Columns.Add("Name", typeof(string));
                dataTable.Columns.Add("Quantity", typeof(double));
                dataTable.Columns.Add("Price", typeof(double));

                // Populate the DataTable with sample data (e.g., 10,000 rows).
                const int rowCount = 10000;
                for (int i = 1; i <= rowCount; i++)
                {
                    DataRow row = dataTable.NewRow();
                    row["ID"] = i;
                    row["Name"] = $"Item {i}";
                    row["Quantity"] = i % 5 + 1; // Quantity between 1 and 5
                    row["Price"] = Math.Round(10.0 + (i % 100) * 0.5, 2); // Varying price
                    dataTable.Rows.Add(row);
                }

                // Manually write the DataTable to the worksheet starting at cell A2.
                // Row index 1 (second row) and column index 0 (A column).
                int startRow = 1;
                int startCol = 0;

                // Write column headers if required.
                for (int c = 0; c < dataTable.Columns.Count; c++)
                {
                    sheet.Cells[startRow, startCol + c].PutValue(dataTable.Columns[c].ColumnName);
                }

                // Write data rows.
                for (int r = 0; r < dataTable.Rows.Count; r++)
                {
                    DataRow dr = dataTable.Rows[r];
                    for (int c = 0; c < dataTable.Columns.Count; c++)
                    {
                        sheet.Cells[startRow + 1 + r, startCol + c].PutValue(dr[c]);
                    }
                }

                // -----------------------------------------------------------------
                // 3. Recalculate the workbook (formulas are calculated automatically by default).
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 4. Save the modified workbook.
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook processed successfully. Saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}