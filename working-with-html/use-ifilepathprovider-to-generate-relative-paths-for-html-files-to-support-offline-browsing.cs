// Title: Export an Excel workbook to offline‑compatible HTML using a custom IFilePathProvider that creates a Resources sub‑folder (C# Aspose.Cells)
// Common Searches: how to save Aspose.Cells workbook as HTML with relative image paths in C# | C# Aspose.Cells IFilePathProvider example for offline HTML export | generate HTML from Excel using Aspose.Cells and place images in a Resources folder | custom file path provider for Aspose.Cells HTML export to keep auxiliary files together | Aspose.Cells HTMLSaveOptions FilePathProvider relative URLs tutorial
// Tags: custom IFilePathProvider for Aspose.Cells HTML export | relative URLs for HTML resources Aspose.Cells | C# save workbook as HTML separate images | store Aspose.Cells HTML auxiliary files in Resources folder | offline HTML browsing of Excel workbooks with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace HtmlExportWithRelativePaths
{
    // Provides relative URLs for auxiliary files (images, CSS, scripts) generated during HTML export.
    // All files are placed inside a "Resources" sub‑folder next to the HTML file.
    // The example defines a RelativePathProvider that implements IFilePathProvider to return browser‑compatible relative URLs (Resources/<file>) for images, CSS, and scripts generated during HTML export, while also providing the absolute file system path for saving those files. The program creates a sample workbook with a chart, configures HtmlSaveOptions to use this provider (ExportImagesAsBase64 = false, ExportActiveWorksheetOnly = true), and saves the workbook as Products.html in an OutputHtml directory. All auxiliary files are placed in a Resources sub‑folder, enabling the HTML file to be viewed offline with correctly loaded resources.
    public class RelativePathProvider : IFilePathProvider
    {
        private readonly string _htmlFolder;

        public RelativePathProvider(string htmlFolder)
        {
            _htmlFolder = htmlFolder ?? throw new ArgumentNullException(nameof(htmlFolder));
        }

        // Returns the relative path that will be written into the generated HTML.
        public string GetFilePath(string fileName)
        {
            if (string.IsNullOrEmpty(fileName))
                throw new ArgumentException("File name cannot be null or empty.", nameof(fileName));

            string resourcesFolder = Path.Combine(_htmlFolder, "Resources");
            Directory.CreateDirectory(resourcesFolder);

            // Use forward slashes for browser compatibility.
            return Path.Combine("Resources", fileName).Replace('\\', '/');
        }

        // Returns the absolute file system path where the auxiliary file will be saved.
        public string GetFullName(string fileName)
        {
            if (string.IsNullOrEmpty(fileName))
                throw new ArgumentException("File name cannot be null or empty.", nameof(fileName));

            string resourcesFolder = Path.Combine(_htmlFolder, "Resources");
            Directory.CreateDirectory(resourcesFolder);

            return Path.Combine(resourcesFolder, fileName);
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare output folder
                // -----------------------------------------------------------------
                string baseDir = Environment.CurrentDirectory;
                string outputDir = Path.Combine(baseDir, "OutputHtml");
                Directory.CreateDirectory(outputDir);

                // -----------------------------------------------------------------
                // 2. Create a sample workbook (replace with loading a file if needed)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Products";

                // Populate data that will be used by the chart.
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(60);

                // Add a simple column chart so that the HTML export creates an image file.
                try
                {
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                    Chart chart = sheet.Charts[chartIndex];
                    chart.NSeries.Add("B2:B4", true);
                    chart.NSeries.CategoryData = "A2:A4";
                    chart.Title.Text = "Product Quantities";
                }
                catch (Exception chartEx)
                {
                    Console.Error.WriteLine("Failed to create chart: " + chartEx.Message);
                }

                // -----------------------------------------------------------------
                // 3. Configure HTML save options with the custom IFilePathProvider
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportImagesAsBase64 = false,               // Save images as separate files
                    ExportActiveWorksheetOnly = true,           // Export only the prepared worksheet
                    FilePathProvider = new RelativePathProvider(outputDir) // Use relative‑path provider
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as HTML
                // -----------------------------------------------------------------
                string htmlFilePath = Path.Combine(outputDir, "Products.html");
                workbook.Save(htmlFilePath, htmlOptions);

                Console.WriteLine("HTML export completed successfully.");
                Console.WriteLine($"HTML file: {htmlFilePath}");
                Console.WriteLine("All auxiliary files are stored in the 'Resources' sub‑folder.");
                Console.WriteLine("Open the HTML file offline; images will load correctly.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the HTML export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
