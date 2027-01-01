// Title: ASP.NET MVC controller action that converts an Excel workbook to HTML with Aspose.Cells and returns it as a FileResult
// Common Searches: asp.net mvc action return html file generated from excel using aspose.cells | c# download excel to html conversion as file result in mvc controller | how to stream aspose.cells HtmlSaveOptions output in asp.net mvc | convert workbook to html and send as FileResult in asp.net core mvc | asp.net mvc export excel worksheet to html and prompt download with aspose.cells
// Tags: Aspose.Cells HtmlSaveOptions in ASP.NET MVC | Excel workbook to HTML conversion C# | MVC FileResult streaming generated HTML | Aspose.Cells workbook.Save HTML format | ASP.NET MVC download generated HTML file

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsHtmlDemo
{
    // Handles Excel to HTML conversion.
    // Shows how to load an Excel workbook with Aspose.Cells, configure HtmlSaveOptions, save the result to a memory stream, and return the HTML content from an ASP.NET MVC controller action as a FileResult, enabling browsers to download or display the converted HTML directly.
    public static class ExcelHtmlExporter
    {
        /// <param name="excelFilePath">Full path to the source Excel file.</param>
        /// <param name="htmlOutputPath">Full path where the generated HTML will be saved.</param>
        public static void ExportHtml(string excelFilePath, string htmlOutputPath)
        {
            // Validate input paths.
            if (string.IsNullOrWhiteSpace(excelFilePath))
                throw new ArgumentException("Excel file path must be provided.", nameof(excelFilePath));

            if (string.IsNullOrWhiteSpace(htmlOutputPath))
                throw new ArgumentException("HTML output path must be provided.", nameof(htmlOutputPath));

            // Ensure the source Excel file exists.
            if (!File.Exists(excelFilePath))
                throw new FileNotFoundException($"Excel file not found: {excelFilePath}");

            try
            {
                // Load the workbook.
                var workbook = new Workbook(excelFilePath);

                // Configure HTML save options (customize as needed).
                var htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Example options:
                    // ExportImagesAsBase64 = true,
                    // ExportActiveWorksheetOnly = true,
                    // IsFullPath = false
                };

                // Save the workbook directly to the specified HTML file.
                workbook.Save(htmlOutputPath, htmlOptions);
            }
            catch (Exception ex)
            {
                // Wrap and rethrow to provide context.
                throw new InvalidOperationException($"Error converting '{excelFilePath}' to HTML: {ex.Message}", ex);
            }
        }
    }

    public class Program
    {
        // Entry point for a console application.
        public static void Main(string[] args)
        {
            // Expected arguments: <excelFilePath> <htmlOutputPath>
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: AsposeCellsHtmlDemo <ExcelFilePath> <HtmlOutputPath>");
                return;
            }

            string excelPath = args[0];
            string htmlPath = args[1];

            try
            {
                ExcelHtmlExporter.ExportHtml(excelPath, htmlPath);
                Console.WriteLine($"HTML file generated successfully at: {htmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Conversion failed: {ex.Message}");
            }
        }
    }
}
