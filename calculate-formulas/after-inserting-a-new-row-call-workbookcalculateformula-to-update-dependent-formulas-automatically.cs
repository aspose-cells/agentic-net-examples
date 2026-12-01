// Title: Insert a row and automatically recalculate dependent formulas in an Excel workbook with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells insert a row and refresh formulas | how to recalculate Excel formulas after inserting rows using Aspose.Cells | Aspose.Cells Workbook.CalculateFormula after InsertRows example | update SUM total automatically when adding rows in .NET with Aspose.Cells
// Tags: insert rows Aspose.Cells C# | Workbook.CalculateFormula usage | automatic formula refresh after row insertion | Excel SUM update Aspose.Cells | programmatic Excel row insertion .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsRowInsertAndRecalc
{
    // The sample loads or creates an Excel workbook, inserts a new row at a specified index, writes values into the inserted row, calls Workbook.CalculateFormula to recalculate all dependent formulas (e.g., a SUM total), and saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Ensure Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Total.NET.lic");

            Workbook workbook;

            // Load existing workbook or create a new one with sample data and formulas
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                    Console.WriteLine("Creating a new workbook instead.");
                    workbook = CreateSampleWorkbook();
                }
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook.");
                workbook = CreateSampleWorkbook();
            }

            // Work with the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Display current data before insertion
            Console.WriteLine("\n--- Before Row Insertion ---");
            PrintSampleData(cells);

            // Insert a new row at index 2 (third row, zero‑based)
            int insertRowIndex = 2;
            int rowsToInsert = 1;
            cells.InsertRows(insertRowIndex, rowsToInsert);
            Console.WriteLine($"\nInserted {rowsToInsert} row(s) at index {insertRowIndex}.");

            // Optionally, put some data into the newly inserted row
            cells[insertRowIndex, 0].PutValue("Inserted Item");
            cells[insertRowIndex, 1].PutValue(999);

            // Recalculate all formulas in the workbook
            try
            {
                workbook.CalculateFormula();
                Console.WriteLine("Workbook formulas recalculated successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during formula calculation: {ex.Message}");
            }

            // Display data after insertion and recalculation
            Console.WriteLine("\n--- After Row Insertion and Recalculation ---");
            PrintSampleData(cells);

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            // Header
            c["A1"].PutValue("Item");
            c["B1"].PutValue("Amount");

            // Sample rows
            c["A2"].PutValue("Apple");
            c["B2"].PutValue(10);
            c["A3"].PutValue("Banana");
            c["B3"].PutValue(20);
            c["A4"].PutValue("Cherry");
            c["B4"].PutValue(30);

            // Total formula (sum of column B)
            c["A5"].PutValue("Total");
            c["B5"].Formula = "=SUM(B2:B4)";

            // Initial calculation so the total is populated
            wb.CalculateFormula();

            return wb;
        }

        /// <summary>
        /// Prints a small range of cells to the console for demonstration.
        /// </summary>
        private static void PrintSampleData(Cells cells)
        {
            // Determine the used range
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    string value = cell.IsFormula ? $"{cell.Formula} = {cell.Value}" : cell.Value?.ToString() ?? string.Empty;
                    Console.Write($"{value}\t");
                }
                Console.WriteLine();
            }
        }
    }
}
