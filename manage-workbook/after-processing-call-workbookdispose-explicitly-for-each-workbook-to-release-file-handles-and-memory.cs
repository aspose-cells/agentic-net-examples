// Title: Explicitly disposing Aspose.Cells Workbook objects in C# to release file handles and free memory
// Common Searches: C# how to release Excel file handles after saving with Aspose.Cells | using Workbook.Dispose to avoid memory leaks in Aspose.Cells .NET | best practice for disposing Aspose.Cells Workbook in a finally block | prevent file lock when processing Excel with Aspose.Cells C# | free resources after creating and saving a new workbook with Aspose.Cells
// Tags: Aspose.Cells workbook disposal pattern | Excel file handle release in Aspose.Cells | prevent workbook file lock Aspose.Cells | memory cleanup for Aspose.Cells workbooks | using Workbook.Dispose with SaveFormat.Xlsx

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsDemo
{
    // The example demonstrates loading an existing Excel file, modifying its content, adding a worksheet, saving the workbook, and then calling Workbook.Dispose inside a finally block to free resources. It also shows creating a new workbook, populating data and formulas, saving it, and explicitly disposing the object to release file handles and memory.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments.
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsDemo <inputExcelFilePath> [outputExcelFilePath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "ProcessedOutput.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // ------------------------------------------------------------
            // 1. Load an existing workbook, modify it, save, and dispose.
            // ------------------------------------------------------------
            Workbook sourceWorkbook = null;
            try
            {
                // Load the workbook from the specified file.
                sourceWorkbook = new Workbook(inputPath);

                // Access the first worksheet.
                Worksheet ws = sourceWorkbook.Worksheets[0];

                // Example modification: write a timestamp into cell A1.
                ws.Cells["A1"].PutValue($"Processed on {DateTime.Now:u}");

                // Example addition: create a new worksheet and add some data.
                int newSheetIndex = sourceWorkbook.Worksheets.Add();
                Worksheet newWs = sourceWorkbook.Worksheets[newSheetIndex];
                newWs.Name = "Summary";
                newWs.Cells["A1"].PutValue("Summary Sheet");
                newWs.Cells["A2"].PutValue("Rows in original sheet:");
                newWs.Cells["B2"].PutValue(sourceWorkbook.Worksheets[0].Cells.MaxDataRow + 1);

                // Save the modified workbook.
                sourceWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Successfully processed and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook \"{inputPath}\": {ex.Message}");
            }
            finally
            {
                // Explicitly release resources held by the workbook.
                if (sourceWorkbook != null)
                {
                    sourceWorkbook.Dispose();
                    Console.WriteLine("Disposed source workbook.");
                }
            }

            // ------------------------------------------------------------
            // 2. Create a brand‑new workbook, populate it, save, and dispose.
            // ------------------------------------------------------------
            Workbook newWorkbook = null;
            try
            {
                newWorkbook = new Workbook(); // default format is Xlsx

                Worksheet sheet = newWorkbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate header row.
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Score");

                // Populate some sample rows.
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["C2"].PutValue(85);

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");
                sheet.Cells["C3"].PutValue(92);

                // Apply a simple formula to calculate average score.
                sheet.Cells["C4"].Formula = "=AVERAGE(C2:C3)";
                sheet.Cells["B4"].PutValue("Average");

                // Recalculate formulas.
                newWorkbook.CalculateFormula();

                string newWorkbookPath = "NewWorkbook.xlsx";
                newWorkbook.Save(newWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Created new workbook and saved to \"{newWorkbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating new workbook: {ex.Message}");
            }
            finally
            {
                // Explicitly release resources held by the new workbook.
                if (newWorkbook != null)
                {
                    newWorkbook.Dispose();
                    Console.WriteLine("Disposed new workbook.");
                }
            }
        }
    }
}
