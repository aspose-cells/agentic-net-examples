// Title: How to implement a custom IFilePathProvider in Aspose.Cells C# to export each worksheet as a separate HTML file while preserving internal hyperlinks
// Common Searches: Aspose.Cells C# export each worksheet to its own HTML file with custom file paths | preserve Excel internal hyperlinks when saving a workbook as HTML using IFilePathProvider | generate filesystem‑safe file names for worksheet HTML output in Aspose.Cells | configure HtmlSaveOptions FilePathProvider to create a folder for worksheet HTML files | C# example of custom IFilePathProvider for multi‑sheet HTML export
// Tags: Aspose.Cells custom file path provider | separate HTML files per worksheet | preserve worksheet hyperlinks in HTML export | HtmlSaveOptions FilePathProvider usage | C# safe file name generation for HTML export

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // Custom implementation of IFilePathProvider.
    // Generates a distinct HTML file name for each worksheet inside the "HtmlExport" folder.
    // The example defines a CustomFilePathProvider that implements IFilePathProvider to generate a filesystem‑safe absolute path inside an "HtmlExport" folder for each worksheet's HTML file. It creates a workbook with two sheets, adds internal hyperlinks between them, configures HtmlSaveOptions (including ExportActiveWorksheetOnly = false and the custom provider), and saves the workbook as a master index.html while producing individual worksheet HTML files that retain the original hyperlinks.
    public class CustomFilePathProvider : IFilePathProvider
    {
        // Aspose.Cells calls this method for each generated file name (e.g., "Sheet1.html").
        // Return the absolute path where the file should be saved.
        public string GetFullName(string fileName)
        {
            // Ensure the export folder exists.
            string exportFolder = Path.Combine(Directory.GetCurrentDirectory(), "HtmlExport");
            Directory.CreateDirectory(exportFolder);

            // Make the file name file‑system safe (replace illegal characters).
            string safeFileName = fileName.Replace(" ", "_")
                                          .Replace("/", "_")
                                          .Replace("\\", "_")
                                          .Replace("*", "_")
                                          .Replace("?", "_")
                                          .Replace("\"", "_")
                                          .Replace("<", "_")
                                          .Replace(">", "_")
                                          .Replace("|", "_");

            // Return the absolute path.
            return Path.Combine(exportFolder, safeFileName);
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with two worksheets and add sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // First worksheet – default name "Sheet1"
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Summary";
                sheet1.Cells["A1"].PutValue("Welcome to the summary sheet.");
                sheet1.Cells["A2"].PutValue("Click the link below to go to the details sheet.");

                // Second worksheet – add a new sheet named "Details"
                int detailsIndex = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[detailsIndex];
                sheet2.Name = "Details";
                sheet2.Cells["A1"].PutValue("This is the details sheet.");
                sheet2.Cells["A2"].PutValue("Back to summary");

                // -----------------------------------------------------------------
                // 2. Add internal hyperlinks between worksheets.
                // -----------------------------------------------------------------
                sheet1.Hyperlinks.Add("A2", 1, 1, "#Details!A1");
                sheet2.Hyperlinks.Add("A2", 1, 1, "#Summary!A1");

                // -----------------------------------------------------------------
                // 3. Configure HtmlSaveOptions.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = false, // Export every worksheet.
                    ExportImagesAsBase64 = true,       // Embed images.
                    FilePathProvider = new CustomFilePathProvider()
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as HTML.
                // -----------------------------------------------------------------
                string masterHtmlPath = Path.Combine(Directory.GetCurrentDirectory(), "HtmlExport", "index.html");
                string masterFolder = Path.GetDirectoryName(masterHtmlPath);
                if (!string.IsNullOrEmpty(masterFolder))
                {
                    Directory.CreateDirectory(masterFolder);
                }

                workbook.Save(masterHtmlPath, htmlOptions);
                Console.WriteLine("Workbook successfully exported to HTML.");
                Console.WriteLine($"Master file: {masterHtmlPath}");
                Console.WriteLine("Individual worksheet files are located in the same folder.");

                // -----------------------------------------------------------------
                // 5. Optional preview of the generated master HTML.
                // -----------------------------------------------------------------
                if (File.Exists(masterHtmlPath))
                {
                    string[] lines = File.ReadAllLines(masterHtmlPath);
                    Console.WriteLine("\n--- Preview of generated master HTML (first 10 lines) ---");
                    for (int i = 0; i < Math.Min(10, lines.Length); i++)
                    {
                        Console.WriteLine(lines[i]);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
