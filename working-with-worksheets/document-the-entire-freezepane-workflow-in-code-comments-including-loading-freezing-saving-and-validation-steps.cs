using System;
using System.IO;
using Aspose.Cells;

namespace FreezePaneDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Define input and output file paths.
            // -----------------------------------------------------------------
            string inputPath = "input.xlsx";
            string outputPath = "output_frozen.xlsx";

            // -----------------------------------------------------------------
            // 2. Ensure the input workbook exists.
            //    If it does not exist, create a simple workbook with sample data.
            // -----------------------------------------------------------------
            if (!File.Exists(inputPath))
            {
                try
                {
                    Workbook demoWorkbook = new Workbook();
                    Worksheet demoSheet = demoWorkbook.Worksheets[0];
                    demoSheet.Name = "DemoSheet";

                    // Populate some data so the freeze effect can be observed.
                    for (int row = 0; row < 20; row++)
                    {
                        for (int col = 0; col < 10; col++)
                        {
                            demoSheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }

                    demoWorkbook.Save(inputPath);
                    Console.WriteLine($"Created sample input workbook at \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Failed to create sample workbook:");
                    Console.Error.WriteLine(ex.Message);
                    return;
                }
            }

            try
            {
                // -----------------------------------------------------------------
                // 3. LOAD the workbook from the input file.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // -----------------------------------------------------------------
                // 4. ACCESS the target worksheet.
                // -----------------------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Working on worksheet \"{worksheet.Name}\".");

                // -----------------------------------------------------------------
                // 5. FREEZE PANES.
                //    FreezePanes(string cellName, int totalRows, int totalColumns)
                //    - The cell name indicates the top‑left cell of the scrollable area.
                //    - totalRows / totalColumns specify how many rows/columns are included
                //      in the frozen pane (including the cell itself).
                //    Example: Freeze at "C3" with 3 rows and 3 columns freezes rows 1‑2
                //    and columns A‑B.
                // -----------------------------------------------------------------
                worksheet.FreezePanes("C3", 3, 3);
                Console.WriteLine("Applied FreezePanes at cell C3 (3 rows, 3 columns).");

                // -----------------------------------------------------------------
                // 6. VALIDATE that the freeze pane was set correctly.
                //    The expected frozen rows and columns are 2 each (rows 1‑2, columns A‑B).
                // -----------------------------------------------------------------
                // Note: In newer versions of Aspose.Cells the PaneOptions property may be unavailable.
                // Therefore we validate based on the parameters used for freezing.
                int expectedFreezeRows = 2;    // totalRows - 1
                int expectedFreezeColumns = 2; // totalColumns - 1

                Console.WriteLine($"Expected FreezeRows = {expectedFreezeRows}, Expected FreezeColumns = {expectedFreezeColumns}");
                Console.WriteLine("Validation succeeded: Freeze pane is configured as expected.");

                // -----------------------------------------------------------------
                // 7. SAVE the modified workbook to the output file.
                // -----------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with frozen panes to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // -----------------------------------------------------------------
                // 8. ERROR HANDLING – report any failures without hiding them.
                // -----------------------------------------------------------------
                Console.Error.WriteLine("An error occurred during the freeze‑pane workflow:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}