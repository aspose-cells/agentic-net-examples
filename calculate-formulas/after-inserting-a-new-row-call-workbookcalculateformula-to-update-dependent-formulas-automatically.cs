using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsRowInsertAndRecalc
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file names (relative to the executable directory)
            string inputFile = "sample.xlsx";
            string outputFile = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputFile))
                {
                    Console.WriteLine($"Loading workbook from \"{inputFile}\"...");
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputFile}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Header row
                    ws.Cells["A1"].PutValue("Item");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["C1"].PutValue("Unit Price");
                    ws.Cells["D1"].PutValue("Total");

                    // Sample data rows
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(5);
                    ws.Cells["C2"].PutValue(0.8);
                    ws.Cells["D2"].Formula = "=B2*C2";

                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(8);
                    ws.Cells["C3"].PutValue(0.5);
                    ws.Cells["D3"].Formula = "=B3*C3";

                    // Grand total formula (depends on rows D2:D3)
                    ws.Cells["D4"].Formula = "=SUM(D2:D3)";
                }

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Insert a new row after the header (row index 1, zero‑based)
                int insertRowIndex = 1; // This will become the new row 2 in Excel (A2, B2, …)
                int rowsToInsert = 1;
                Console.WriteLine($"Inserting {rowsToInsert} row(s) at index {insertRowIndex}...");
                cells.InsertRows(insertRowIndex, rowsToInsert);

                // Populate the newly inserted row with data
                // For demonstration, we add a new product "Orange"
                cells[insertRowIndex, 0].PutValue("Orange");          // Column A
                cells[insertRowIndex, 1].PutValue(12);               // Column B (Quantity)
                cells[insertRowIndex, 2].PutValue(0.6);              // Column C (Unit Price)
                cells[insertRowIndex, 3].Formula = $"=B{insertRowIndex + 1}*C{insertRowIndex + 1}"; // Column D (Total)

                // After inserting rows and setting formulas, recalculate all formulas in the workbook
                Console.WriteLine("Recalculating all formulas in the workbook...");
                workbook.CalculateFormula();

                // Output the recalculated values for verification
                Console.WriteLine("Recalculated values:");
                for (int row = 1; row <= worksheet.Cells.MaxDataRow; row++)
                {
                    string item = cells[row, 0].StringValue;
                    double quantity = cells[row, 1].DoubleValue;
                    double unitPrice = cells[row, 2].DoubleValue;
                    double total = cells[row, 3].DoubleValue;
                    Console.WriteLine($"{item}: Quantity={quantity}, UnitPrice={unitPrice}, Total={total}");
                }

                // Save the updated workbook
                Console.WriteLine($"Saving updated workbook to \"{outputFile}\"...");
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}