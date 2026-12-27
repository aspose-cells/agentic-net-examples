using System;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace AsposeCellsCircularReferenceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the resulting ODS file
            const string outputPath = "CircularReferenceDemo.ods";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 2. Insert formulas that create a circular reference
                //    A1 = B1 + 1
                //    B1 = A1 + 1   <-- circular reference
                // ------------------------------------------------------------
                cells["A1"].Formula = "=B1+1";
                cells["B1"].Formula = "=A1+1";

                // ------------------------------------------------------------
                // 3. Perform calculation. The engine will detect the circular
                //    reference and set the cells to the #REF! error value.
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 4. Scan the worksheet for cells that contain errors and report them
                // ------------------------------------------------------------
                bool hasCircularError = false;
                foreach (Cell cell in cells)
                {
                    if (cell.Type == CellValueType.IsError)
                    {
                        // The error type for a circular reference is #REF!
                        Console.WriteLine($"Error detected at {cell.Name}: {cell.StringValue}");
                        hasCircularError = true;
                    }
                }

                if (!hasCircularError)
                {
                    Console.WriteLine("No circular reference errors were detected.");
                }

                // ------------------------------------------------------------
                // 5. Save the workbook as an OpenDocument Spreadsheet (ODS) file
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Ods);
                Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
            }
            catch (CellsException cex)
            {
                // Aspose.Cells specific exceptions
                Console.WriteLine($"Aspose.Cells exception: {cex.Message}");
            }
            catch (Exception ex)
            {
                // General exceptions
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}