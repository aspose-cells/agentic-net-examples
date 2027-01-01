// Title: Export Excel workbook to HTML while preserving worksheet order with a custom IFilePathProvider (Aspose.Cells for .NET)
// Common Searches: how to keep worksheet order when saving Excel as HTML using Aspose.Cells C# | example of custom IFilePathProvider for Aspose.Cells HTML export that maintains sheet sequence | Aspose.Cells HtmlSaveOptions export all worksheets without reordering in .NET | generate per‑worksheet HTML files with deterministic filenames using Aspose.Cells | C# code to export a workbook to an HTML folder while preserving original sheet order
// Tags: IFilePathProvider implementation for deterministic HTML filenames | maintain original sheet order in Aspose.Cells HTML output | HtmlSaveOptions ExportActiveWorksheetOnly false usage | per‑worksheet HTML file generation with safe file names | Aspose.Cells .NET export workbook to HTML folder

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // Custom file path provider that preserves the original worksheet order
    // by generating file names based on the original path while ensuring they are file‑system safe.
    // The sample defines a PreserveOrderFilePathProvider that implements IFilePathProvider to create file‑system‑safe, deterministic names for each worksheet's HTML file, ensuring the original worksheet order is retained. HtmlSaveOptions are configured with ExportActiveWorksheetOnly set to false and the custom provider assigned. The program loads (or creates) an Excel workbook, saves it to a designated HTML folder, and outputs separate HTML files for each sheet while preserving their sequence.
    public class PreserveOrderFilePathProvider : IFilePathProvider
    {
        // Called by Aspose.Cells when generating external resource files (e.g., per‑worksheet HTML files).
        public string GetFullName(string originalPath)
        {
            // Keep the original extension if present; otherwise default to ".html".
            string extension = Path.GetExtension(originalPath);
            if (string.IsNullOrEmpty(extension))
            {
                extension = ".html";
            }

            // Extract the file name without extension and make it safe for the file system.
            string fileNameWithoutExt = Path.GetFileNameWithoutExtension(originalPath);
            string safeFileName = MakeFileSystemSafe(fileNameWithoutExt);

            // Return the deterministic, safe file name preserving order.
            return $"{safeFileName}{extension}";
        }

        // Some Aspose.Cells versions define an overload with an extra extension parameter.
        // Implement it to satisfy the interface if required.
        public string GetFullName(string originalPath, string extension)
        {
            // Reuse the primary implementation; the extra extension argument is ignored because
            // the originalPath already contains the needed extension information.
            return GetFullName(originalPath);
        }

        // Helper to replace characters that are invalid in file names.
        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the source workbook. Change as needed.
                string inputPath = "input.xlsx";

                // If the input file does not exist, create a sample workbook.
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook (File.Exists already checked above).
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded. Contains {workbook.Worksheets.Count} worksheets.");

                // Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export all worksheets (default). Setting explicitly for clarity.
                    ExportActiveWorksheetOnly = false,

                    // Use the custom file path provider that preserves worksheet order.
                    FilePathProvider = new PreserveOrderFilePathProvider()
                };

                // Destination folder for HTML output.
                string outputFolder = "HtmlOutput";
                Directory.CreateDirectory(outputFolder);

                // Main HTML file name.
                string mainHtmlPath = Path.Combine(outputFolder, "Workbook.html");

                // Save the workbook as HTML.
                workbook.Save(mainHtmlPath, htmlOptions);
                Console.WriteLine($"Workbook successfully exported to HTML at '{mainHtmlPath}'.");
                Console.WriteLine("Generated files:");
                foreach (var file in Directory.GetFiles(outputFolder))
                {
                    Console.WriteLine("  " + Path.GetFileName(file));
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during HTML export:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        // Helper method to create a simple workbook with three worksheets.
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();

                // Worksheet 1
                Worksheet ws1 = wb.Worksheets[0];
                ws1.Name = "FirstSheet";
                ws1.Cells["A1"].PutValue("First sheet data");
                ws1.Cells["B2"].PutValue(123);

                // Worksheet 2
                Worksheet ws2 = wb.Worksheets.Add("SecondSheet");
                ws2.Cells["A1"].PutValue("Second sheet data");
                ws2.Cells["C3"].PutValue(456.78);

                // Worksheet 3
                Worksheet ws3 = wb.Worksheets.Add("ThirdSheet");
                ws3.Cells["A1"].PutValue("Third sheet data");
                ws3.Cells["D4"].PutValue(DateTime.Now);

                wb.Save(path);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create sample workbook: {ex.Message}");
                throw;
            }
        }
    }
}
