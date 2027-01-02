using System;
using Aspose.Cells;

namespace AsposeCellsCircularReferenceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Introduce a circular reference:
                // A1 = =B1
                // B1 = =A1
                cells["A1"].Formula = "=B1";
                cells["B1"].Formula = "=A1";

                Console.WriteLine("Attempting to calculate formulas that contain a circular reference...");

                try
                {
                    // This call triggers formula evaluation for the entire workbook.
                    // When a circular reference exists, Aspose.Cells throws a CellsException.
                    workbook.CalculateFormula();
                    Console.WriteLine("Calculation completed without errors (unexpected).");
                }
                catch (CellsException ex)
                {
                    // Detect circular reference via message inspection (fallback approach)
                    bool isCircular = ex.Message != null &&
                                      ex.Message.IndexOf("circular reference", StringComparison.OrdinalIgnoreCase) >= 0;

                    if (isCircular)
                    {
                        Console.WriteLine("Circular reference detected!");
                        Console.WriteLine($"Message: {ex.Message}");
                    }
                    else
                    {
                        Console.WriteLine("A calculation error occurred, but it is not a circular reference.");
                        Console.WriteLine($"Message: {ex.Message}");
                    }
                }
                catch (Exception ex)
                {
                    // Catch any other unexpected exceptions.
                    Console.WriteLine("An unexpected exception was thrown during calculation:");
                    Console.WriteLine(ex.ToString());
                }

                // Save the workbook to see the formulas as they were before calculation.
                string outputPath = "CircularReferenceDemo.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to save the workbook:");
                    Console.WriteLine(ex.ToString());
                }
            }
            catch (Exception ex)
            {
                // Top‑level safety net.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}