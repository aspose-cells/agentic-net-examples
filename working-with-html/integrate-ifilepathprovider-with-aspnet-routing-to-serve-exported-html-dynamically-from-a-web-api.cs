// Title: Use IFilePathProvider in ASP.NET Core Web API to dynamically serve Aspose.Cells HTML export
// Common Searches: how to implement IFilePathProvider for Aspose.Cells HTML export in ASP.NET Core Web API | serve generated HTML from Aspose.Cells conversion through a .NET Core controller | ASP.NET Core route that returns an Aspose.Cells HTML file saved by a custom file path provider | C# example of saving Aspose.Cells HTML output to a configurable folder and returning it via API | securely map logical file name to physical path when exporting Excel to HTML with Aspose.Cells
// Tags: Aspose.Cells HTML export using custom IFilePathProvider | ASP.NET Core Web API serving generated HTML files | secure logical file name to physical path mapping .NET | configurable export folder for Aspose.Cells HTML output | dynamic routing of saved HTML content in ASP.NET Core

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsWebExport
{
    // Simple contract that mimics Aspose.Cells IFilePathProvider (if it exists in the SDK)
    public interface IFilePathProvider
    {
        /// <param name="logicalFileName">Logical name (e.g., "report.html")</param>
        /// <returns>Absolute path where the file should be stored.</returns>
        string GetFilePath(string logicalFileName);
    }

    // Default implementation that stores files under a configurable root folder.
    // The example defines an IFilePathProvider interface and a PhysicalFilePathProvider that creates a configurable root folder, sanitizes logical file names, and returns absolute paths. It loads an Excel workbook, converts it to HTML with Aspose.Cells (embedding images as Base64), saves the HTML to the provider‑determined location, and demonstrates how the path can be used in an ASP.NET Core Web API to serve the generated HTML dynamically.
    public class PhysicalFilePathProvider : IFilePathProvider
    {
        private readonly string _rootFolder;

        public PhysicalFilePathProvider(string rootFolder)
        {
            if (string.IsNullOrWhiteSpace(rootFolder))
                throw new ArgumentException("Root folder must be a non‑empty path.", nameof(rootFolder));

            _rootFolder = Path.GetFullPath(rootFolder);
            // Ensure the folder exists at construction time.
            Directory.CreateDirectory(_rootFolder);
        }

        public string GetFilePath(string logicalFileName)
        {
            if (string.IsNullOrWhiteSpace(logicalFileName))
                throw new ArgumentException("Logical file name cannot be null or empty.", nameof(logicalFileName));

            // Sanitize the file name to avoid path traversal attacks.
            string safeFileName = Path.GetFileName(logicalFileName);
            return Path.Combine(_rootFolder, safeFileName);
        }
    }

    public class Program
    {
        // Entry point.
        public static void Main(string[] args)
        {
            try
            {
                // Expect the Excel file name as the first argument.
                if (args.Length == 0 || string.IsNullOrWhiteSpace(args[0]))
                {
                    Console.WriteLine("Usage: AsposeCellsWebExport <ExcelFileName>");
                    return;
                }

                string excelFileName = Path.GetFileName(args[0]);

                // Build paths.
                string inputFolder = Path.Combine(AppContext.BaseDirectory, "Input");
                string excelFilePath = Path.Combine(inputFolder, excelFileName);

                if (!File.Exists(excelFilePath))
                {
                    Console.WriteLine($"Excel file '{excelFileName}' not found in the Input folder: {inputFolder}");
                    return;
                }

                // Prepare the provider for HTML output.
                string exportRoot = Path.Combine(AppContext.BaseDirectory, "ExportedHtml");
                IFilePathProvider pathProvider = new PhysicalFilePathProvider(exportRoot);

                string htmlFileName = Path.ChangeExtension(excelFileName, ".html");
                string htmlFilePath = pathProvider.GetFilePath(htmlFileName);

                // Load the workbook and convert to HTML.
                var workbook = new Workbook(excelFilePath);
                var htmlOptions = new HtmlSaveOptions
                {
                    ExportImagesAsBase64 = true
                };

                workbook.Save(htmlFilePath, htmlOptions);
                Console.WriteLine($"Successfully exported '{excelFileName}' to HTML:");
                Console.WriteLine(htmlFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
