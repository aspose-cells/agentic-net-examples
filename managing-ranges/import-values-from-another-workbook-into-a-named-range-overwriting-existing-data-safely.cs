// Title: Copy a 3x3 range from one Excel workbook to a named range in another workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy range from one workbook to a named range in another workbook | How to overwrite a named range with data from a different Excel file using Aspose.Cells .NET | Validate source and target range dimensions before copying with Aspose.Cells C# | Programmatically create and reference named ranges in Aspose.Cells for .NET | Copy values, formulas, and formatting between workbooks using Aspose.Cells C#
// Tags: copy range between workbooks Aspose.Cells | overwrite named range Aspose.Cells | range size validation Aspose.Cells | create demo workbook Aspose.Cells | retrieve named range by name Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ImportIntoNamedRange
{
    // The example loads a source and a target workbook, creates demo files if they are missing, defines a 3×3 source range (A1:C3), retrieves the named range "ImportRange" from the target workbook, checks that both ranges have matching dimensions, copies the source range into the named range (overwriting existing content), and saves the updated target workbook.
    class Program
    {
        // Paths to the workbooks – adjust as needed or pass via command‑line arguments.
        private const string SourceWorkbookPath = "Source.xlsx";
        private const string TargetWorkbookPath = "Target.xlsx";

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Ensure the source workbook exists (create a demo if missing).
                // -----------------------------------------------------------------
                if (!File.Exists(SourceWorkbookPath))
                {
                    CreateDemoSourceWorkbook(SourceWorkbookPath);
                    Console.WriteLine($"Demo source workbook created at '{SourceWorkbookPath}'.");
                }

                // -----------------------------------------------------------------
                // 2. Ensure the target workbook exists and contains a named range.
                // -----------------------------------------------------------------
                if (!File.Exists(TargetWorkbookPath))
                {
                    CreateDemoTargetWorkbook(TargetWorkbookPath);
                    Console.WriteLine($"Demo target workbook created at '{TargetWorkbookPath}'.");
                }

                // -----------------------------------------------------------------
                // 3. Load both workbooks.
                // -----------------------------------------------------------------
                Workbook sourceWb = new Workbook(SourceWorkbookPath);
                Workbook targetWb = new Workbook(TargetWorkbookPath);

                // -----------------------------------------------------------------
                // 4. Identify the source range.
                //    For this example we use a fixed address, but you could also
                //    retrieve a named range from the source workbook.
                // -----------------------------------------------------------------
                Worksheet sourceSheet = sourceWb.Worksheets[0];
                Aspose.Cells.Range sourceRange = sourceSheet.Cells.CreateRange("A1:C3"); // 3 rows × 3 columns

                // -----------------------------------------------------------------
                // 5. Locate the named range in the target workbook.
                // -----------------------------------------------------------------
                Aspose.Cells.Range targetNamedRange = targetWb.Worksheets.GetRangeByName("ImportRange");
                if (targetNamedRange == null)
                {
                    Console.WriteLine("ERROR: Named range 'ImportRange' was not found in the target workbook.");
                    return;
                }

                // -----------------------------------------------------------------
                // 6. Validate that source and target ranges are compatible.
                //    If they differ, we either resize the target range or abort.
                // -----------------------------------------------------------------
                if (sourceRange.RowCount != targetNamedRange.RowCount ||
                    sourceRange.ColumnCount != targetNamedRange.ColumnCount)
                {
                    Console.WriteLine("ERROR: Source range size does not match the target named range size.");
                    Console.WriteLine($"Source size: {sourceRange.RowCount} rows × {sourceRange.ColumnCount} columns");
                    Console.WriteLine($"Target size: {targetNamedRange.RowCount} rows × {targetNamedRange.ColumnCount} columns");
                    return;
                }

                // -----------------------------------------------------------------
                // 7. Overwrite the target named range with the source data.
                //    The Copy method copies values, formulas, formatting, etc.
                // -----------------------------------------------------------------
                sourceRange.Copy(targetNamedRange);
                Console.WriteLine("Data successfully copied into the named range.");

                // -----------------------------------------------------------------
                // 8. Save the target workbook.
                // -----------------------------------------------------------------
                targetWb.Save(TargetWorkbookPath);
                Console.WriteLine($"Target workbook saved at '{TargetWorkbookPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }

        private static void CreateDemoSourceWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Fill a 3x3 block with sample values.
                int value = 1;
                for (int row = 0; row < 3; row++)
                {
                    for (int col = 0; col < 3; col++)
                    {
                        cells[row, col].PutValue(value++);
                    }
                }

                wb.Save(path);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create demo source workbook: {ex.Message}");
                throw;
            }
        }

        private static void CreateDemoTargetWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Populate the area with placeholder data so we can see the overwrite.
                for (int row = 0; row < 3; row++)
                {
                    for (int col = 0; col < 3; col++)
                    {
                        cells[row, col].PutValue($"Old{row}{col}");
                    }
                }

                // Define the named range.
                Aspose.Cells.Range namedRange = cells.CreateRange("A1:C3");
                namedRange.Name = "ImportRange";

                wb.Save(path);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create demo target workbook: {ex.Message}");
                throw;
            }
        }
    }
}
