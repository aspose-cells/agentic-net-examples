using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsImageDeletionScheduler
{
    // Simple class that encapsulates file‑deletion logic
    public static class FileDeletionHelper
    {
        public static void DeleteFile(string filePath)
        {
            try
            {
                if (File.Exists(filePath))
                {
                    File.Delete(filePath);
                    Console.WriteLine($"[{DateTime.Now}] Deleted file: {filePath}");
                }
                else
                {
                    Console.WriteLine($"[{DateTime.Now}] File not found (already deleted?): {filePath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[{DateTime.Now}] Error deleting file '{filePath}': {ex.Message}");
            }
        }
    }

    class Program
    {
        // Entry point – async to allow awaiting any asynchronous work
        static async Task Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and render the first worksheet to a PNG file
            // -----------------------------------------------------------------
            string outputImagePath = Path.Combine(Directory.GetCurrentDirectory(), "WorksheetImage.png");

            try
            {
                // Create a new workbook and add some sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Cells["A1"].PutValue("Sample Data");
                sheet.Cells["B2"].PutValue(DateTime.Now);
                sheet.Cells["C3"].PutValue(12345);

                // Configure rendering options for PNG output
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true // Render the whole sheet as a single image
                };

                // Render the worksheet to PNG
                SheetRender renderer = new SheetRender(sheet, renderOptions);
                renderer.ToImage(0, outputImagePath);
                Console.WriteLine($"[{DateTime.Now}] Worksheet rendered to PNG: {outputImagePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[{DateTime.Now}] Error during workbook rendering: {ex.Message}");
                return;
            }

            // ---------------------------------------------------------------
            // 2. Schedule deletion of the PNG after 24 hours using a timer
            // ---------------------------------------------------------------
            Timer deletionTimer = null;
            deletionTimer = new Timer(state =>
            {
                // Perform deletion
                FileDeletionHelper.DeleteFile(outputImagePath);
                // Dispose the timer after it fires once
                deletionTimer?.Dispose();
            }, null, TimeSpan.FromHours(24), Timeout.InfiniteTimeSpan);

            Console.WriteLine($"[{DateTime.Now}] Deletion scheduled for {DateTime.Now.AddHours(24)}");

            // ---------------------------------------------------------------
            // 3. Keep the application alive so the timer can fire
            // ---------------------------------------------------------------
            Console.WriteLine("Press ENTER to exit the program. The scheduled deletion will still occur if the process remains alive.");
            Console.ReadLine();

            // Clean up timer if the program exits early
            deletionTimer?.Dispose();

            await Task.CompletedTask;
        }
    }
}