using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExportTemp
{
    // Custom implementation of IFilePathProvider that directs all exported files to a temporary folder.
    public class TempFilePathProvider : IFilePathProvider
    {
        private readonly string _baseFolder;

        public TempFilePathProvider(string baseFolder)
        {
            _baseFolder = baseFolder ?? throw new ArgumentNullException(nameof(baseFolder));
        }

        // Returns the full path for a given file name inside the temporary folder.
        public string GetFullName(string fileName)
        {
            if (string.IsNullOrEmpty(fileName))
                throw new ArgumentException("File name cannot be null or empty.", nameof(fileName));

            return Path.Combine(_baseFolder, fileName);
        }

        // Returns a temporary folder path that can be used by Aspose when it needs a working directory.
        public string GetTempPath()
        {
            return _baseFolder;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Create a unique temporary folder.
            string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeHtmlExport_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempFolder);
            Console.WriteLine($"Temporary folder created at: {tempFolder}");

            try
            {
                // -----------------------------------------------------------------
                // 1. Build a sample workbook.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data.
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Laptop");
                sheet.Cells["B2"].PutValue(1299.99);
                sheet.Cells["A3"].PutValue("Smartphone");
                sheet.Cells["B3"].PutValue(799.49);
                sheet.Cells["A4"].PutValue("Tablet");
                sheet.Cells["B4"].PutValue(499.00);

                // -----------------------------------------------------------------
                // 2. Prepare HTML export options.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export images as separate files (so we can see the provider in action).
                    ExportImagesAsBase64 = false,
                    // Use the custom file‑path provider to control where the HTML file
                    // and its associated resources (images, CSS, etc.) are written.
                    FilePathProvider = new TempFilePathProvider(tempFolder)
                };

                // -----------------------------------------------------------------
                // 3. Export the workbook (or a specific range) to HTML.
                // -----------------------------------------------------------------
                string htmlFileName = "ExportedSheet.html";
                string htmlFullPath = Path.Combine(tempFolder, htmlFileName);

                // Save the workbook as HTML into the temporary folder.
                workbook.Save(htmlFullPath, htmlOptions);

                // -----------------------------------------------------------------
                // 4. Show what has been written.
                // -----------------------------------------------------------------
                Console.WriteLine("\nFiles written to the temporary folder:");
                foreach (string filePath in Directory.GetFiles(tempFolder))
                {
                    Console.WriteLine($" - {Path.GetFileName(filePath)} (Size: {new FileInfo(filePath).Length} bytes)");
                }

                // Optionally read and display a snippet of the generated HTML.
                if (File.Exists(htmlFullPath))
                {
                    Console.WriteLine("\n--- Begin of generated HTML snippet ---");
                    string htmlContent = File.ReadAllText(htmlFullPath);
                    Console.WriteLine(htmlContent.Substring(0, Math.Min(500, htmlContent.Length)));
                    Console.WriteLine("\n--- End of snippet ---");
                }
                else
                {
                    Console.WriteLine("\nHTML file was not found in the temporary folder. Check the provider implementation.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during export: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // -----------------------------------------------------------------
                // 5. Clean up the temporary folder.
                // -----------------------------------------------------------------
                try
                {
                    if (Directory.Exists(tempFolder))
                    {
                        Directory.Delete(tempFolder, recursive: true);
                        Console.WriteLine($"\nTemporary folder '{tempFolder}' has been deleted.");
                    }
                }
                catch (Exception cleanupEx)
                {
                    Console.WriteLine($"Failed to delete temporary folder: {cleanupEx.Message}");
                }
            }
        }
    }
}