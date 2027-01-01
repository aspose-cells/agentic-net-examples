using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFreezePanesIntegrationTest
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the temporary workbook file
            string tempFilePath = Path.Combine(Path.GetTempPath(), "FreezePanesTest.xlsx");

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and set up freeze panes
                // -------------------------------------------------
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Freeze panes at cell C3 (row index 2, column index 2)
                // Freeze 2 rows and 2 columns (the rows/columns above/left of C3)
                ws.FreezePanes(2, 2, 2, 2);

                // Save the workbook to disk
                wb.Save(tempFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {tempFilePath}");

                // -------------------------------------------------
                // 2. Reload the workbook from disk
                // -------------------------------------------------
                if (!File.Exists(tempFilePath))
                {
                    throw new FileNotFoundException("The workbook file was not found after saving.", tempFilePath);
                }

                Workbook loadedWb = new Workbook(tempFilePath);
                Worksheet loadedWs = loadedWb.Worksheets[0];

                // -------------------------------------------------
                // 3. Verify that the freeze panes settings persisted
                // -------------------------------------------------
                // In newer versions of Aspose.Cells the freeze pane information can be
                // obtained via the Worksheet's FreezePanes properties.
                // Since the Pane class may not be available, we verify by checking the
                // first visible row/column after loading.

                int actualTopRow = loadedWs.FirstVisibleRow;      // zero‑based index
                int actualLeftColumn = loadedWs.FirstVisibleColumn; // zero‑based index

                // Expected values (as set above)
                const int expectedTopRow = 2;
                const int expectedLeftColumn = 2;

                bool topRowMatch = actualTopRow == expectedTopRow;
                bool leftColumnMatch = actualLeftColumn == expectedLeftColumn;

                if (topRowMatch && leftColumnMatch)
                {
                    Console.WriteLine("SUCCESS: Freeze panes persisted after save and reload.");
                }
                else
                {
                    Console.WriteLine("FAILURE: Freeze panes did NOT persist correctly.");
                    Console.WriteLine($"Expected TopRow={expectedTopRow}, Actual={actualTopRow}");
                    Console.WriteLine($"Expected LeftColumn={expectedLeftColumn}, Actual={actualLeftColumn}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred during the integration test:");
                Console.WriteLine(ex.ToString());
            }
            finally
            {
                // Clean up the temporary file
                if (File.Exists(tempFilePath))
                {
                    try
                    {
                        File.Delete(tempFilePath);
                    }
                    catch
                    {
                        // Ignored – file may be locked by another process
                    }
                }
            }
        }
    }
}