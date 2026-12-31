using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsMemoryStreamDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook in memory and apply a style to a source range
                // ------------------------------------------------------------
                Workbook originalWorkbook = new Workbook();
                Worksheet sheet = originalWorkbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some sample data
                cells["A1"].PutValue("Source");
                cells["A2"].PutValue("Data");
                cells["B1"].PutValue("Target");
                cells["B2"].PutValue("Data");

                // Define source and target ranges (A1:A2 and B1:B2)
                AsposeRange sourceRange = cells.CreateRange("A1:A2");
                AsposeRange targetRange = cells.CreateRange("B1:B2");

                // Create a style (e.g., bold, red font, yellow background)
                Style style = originalWorkbook.CreateStyle();
                style.Font.IsBold = true;
                style.Font.Color = Color.Red;
                style.ForegroundColor = Color.Yellow;
                style.Pattern = BackgroundType.Solid;

                // Apply the style to the source range using a StyleFlag that applies all properties
                StyleFlag flag = new StyleFlag { All = true };
                sourceRange.ApplyStyle(style, flag);

                // ------------------------------------------------------------
                // 2. Save the workbook to a MemoryStream (no disk I/O)
                // ------------------------------------------------------------
                byte[] workbookBytes;
                using (MemoryStream ms = new MemoryStream())
                {
                    originalWorkbook.Save(ms, SaveFormat.Xlsx);
                    workbookBytes = ms.ToArray(); // Capture the byte array
                }

                // Dispose the original workbook as we no longer need it
                originalWorkbook.Dispose();

                // ------------------------------------------------------------
                // 3. Load a new workbook from the MemoryStream
                // ------------------------------------------------------------
                using (MemoryStream loadStream = new MemoryStream(workbookBytes))
                {
                    Workbook loadedWorkbook = new Workbook(loadStream);
                    Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                    Cells loadedCells = loadedSheet.Cells;

                    // Re‑create the same ranges in the loaded workbook
                    AsposeRange loadedSource = loadedCells.CreateRange("A1:A2");
                    AsposeRange loadedTarget = loadedCells.CreateRange("B1:B2");

                    // ------------------------------------------------------------
                    // 4. Copy the style from the source range to the target range
                    // ------------------------------------------------------------
                    loadedTarget.CopyStyle(loadedSource);

                    // ------------------------------------------------------------
                    // 5. Verify that the style was copied (output to console)
                    // ------------------------------------------------------------
                    Console.WriteLine("Verifying copied style on target cells:");
                    for (int row = 0; row < loadedTarget.RowCount; row++)
                    {
                        Cell targetCell = loadedTarget[row, 0];
                        Style targetStyle = targetCell.GetStyle();

                        Console.WriteLine($"Cell {targetCell.Name}:");
                        Console.WriteLine($"  Font Bold   : {targetStyle.Font.IsBold}");
                        Console.WriteLine($"  Font Color  : {targetStyle.Font.Color}");
                        Console.WriteLine($"  Background  : {targetStyle.ForegroundColor}");
                        Console.WriteLine($"  Pattern     : {targetStyle.Pattern}");
                    }

                    // No need to save; the workbook stays in memory.
                    loadedWorkbook.Dispose();
                }

                // End of demo
                Console.WriteLine("Style copy operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}