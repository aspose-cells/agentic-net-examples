using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLargeXlsSave
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output XLS file
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "LargeWorkbook.xls");

            // Define a temporary folder for caching large data during save
            string tempCacheFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsCache");
            try
            {
                // Ensure the temporary cache folder exists
                if (!Directory.Exists(tempCacheFolder))
                {
                    Directory.CreateDirectory(tempCacheFolder);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate the worksheet with a large amount of data
                // Example: 200,000 rows with 10 columns of sample data
                const int totalRows = 200_000;
                const int totalColumns = 10;

                for (int row = 0; row < totalRows; row++)
                {
                    for (int col = 0; col < totalColumns; col++)
                    {
                        // Simple data: "R{row}C{col}"
                        cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }

                    // Periodically flush to console to show progress
                    if (row % 20_000 == 0)
                    {
                        Console.WriteLine($"Populated {row} rows...");
                    }
                }

                Console.WriteLine("Data population completed.");

                // Configure save options for XLS with temporary file caching
                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    // Folder where Aspose.Cells can write temporary cache files
                    CachedFileFolder = tempCacheFolder,

                    // Automatically create the folder if it does not exist
                    CreateDirectory = true,

                    // Optional: clear data after saving to free memory (not required here)
                    ClearData = false
                };

                // Save the workbook as XLS using the configured options
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Clean up temporary cache files if desired
                try
                {
                    if (Directory.Exists(tempCacheFolder))
                    {
                        Directory.Delete(tempCacheFolder, true);
                        Console.WriteLine("Temporary cache folder cleaned up.");
                    }
                }
                catch (Exception cleanupEx)
                {
                    Console.WriteLine("Failed to clean temporary cache folder:");
                    Console.WriteLine(cleanupEx.Message);
                }
            }
        }
    }
}