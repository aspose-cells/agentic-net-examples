// Title: Refresh a camera shape after changing its source range using Workbook.RefreshAll in Aspose.Cells for .NET
// Common Searches: c# code to refresh a camera shape after updating source cells with Aspose.Cells | using Workbook.RefreshAll to update camera shape linked to a range in Aspose.Cells .NET | programmatically refresh linked objects including camera shapes in an Excel file with Aspose.Cells | how to ensure camera shape shows latest data after cell modifications in Aspose.Cells for .NET | Aspose.Cells example for refreshing camera shape after cell value change
// Tags: Aspose.Cells refresh camera shape | Workbook.RefreshAll linked objects .NET | update camera shape source range Aspose.Cells | programmatic camera shape refresh C# | camera shape data synchronization Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace CameraShapeRefreshDemo
{
    // The example creates a workbook (if missing), modifies cells A1 and B2, calls Workbook.RefreshAll to refresh all linked objects—including any camera shapes that reference the changed range—and saves the result to a new file, demonstrating how to programmatically refresh a camera shape after its source data changes using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the workbook that will contain the camera shape.
                const string workbookPath = "CameraDemo.xlsx";

                // Create a sample workbook with some data if it does not exist.
                if (!File.Exists(workbookPath))
                {
                    CreateSampleWorkbook(workbookPath);
                    Console.WriteLine($"Sample workbook created: {workbookPath}");
                }

                // Load the workbook safely.
                Workbook workbook;
                try
                {
                    workbook = new Workbook(workbookPath);
                }
                catch (FileNotFoundException)
                {
                    Console.WriteLine($"File not found: {workbookPath}");
                    return;
                }

                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Change the source data that the camera shape references.
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Updated");
                sheet.Cells["B2"].PutValue(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                Console.WriteLine("Source range A1:B2 has been modified.");

                // ------------------------------------------------------------
                // 2. Refresh linked objects (including any camera shapes if present).
                // ------------------------------------------------------------
                try
                {
                    workbook.RefreshAll();
                    Console.WriteLine("Workbook.RefreshAll() called to refresh linked objects.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during RefreshAll: {ex.Message}");
                }

                // ------------------------------------------------------------
                // 3. Save the updated workbook.
                // ------------------------------------------------------------
                const string refreshedPath = "CameraDemo_Refreshed.xlsx";
                workbook.Save(refreshedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved after refresh: {refreshedPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        // Creates a simple workbook with sample data.
        private static void CreateSampleWorkbook(string filePath)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                ws.Cells["A1"].PutValue("Item");
                ws.Cells["B1"].PutValue("Quantity");
                ws.Cells["A2"].PutValue("Apples");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["A3"].PutValue("Oranges");
                ws.Cells["B3"].PutValue(15);

                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating sample workbook: {ex.Message}");
            }
        }
    }
}
