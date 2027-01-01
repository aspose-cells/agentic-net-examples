using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFormulaRecalc
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are supplied, use them; otherwise fall back to default names in the executable directory.
            string inputPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Open the workbook from a file stream.
                using (FileStream stream = new FileStream(inputPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    Workbook workbook = new Workbook(stream);

                    // Access the first worksheet.
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Example modifications:
                    // 1. Write a header.
                    cells["A1"].PutValue("Quantity");
                    cells["B1"].PutValue("Unit Price");
                    cells["C1"].PutValue("Total");

                    // 2. Insert sample data.
                    cells["A2"].PutValue(5);
                    cells["B2"].PutValue(12.99);
                    cells["A3"].PutValue(3);
                    cells["B3"].PutValue(7.5);

                    // 3. Add formulas that calculate total per row.
                    cells["C2"].Formula = "=A2*B2";
                    cells["C3"].Formula = "=A3*B3";

                    // 4. Add a grand total formula.
                    cells["C4"].Formula = "=SUM(C2:C3)";
                    cells["A4"].PutValue("Grand Total");

                    // Recalculate all formulas in the workbook.
                    // This method recalculates the entire workbook, ensuring that any dependent cells are updated.
                    workbook.CalculateFormula();

                    // Output some results to the console for verification.
                    Console.WriteLine("After recalculation:");
                    Console.WriteLine($"C2 (Row 2 Total): {cells["C2"].Value}");
                    Console.WriteLine($"C3 (Row 3 Total): {cells["C3"].Value}");
                    Console.WriteLine($"C4 (Grand Total): {cells["C4"].Value}");

                    // Save the modified workbook to the output path.
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display them.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}