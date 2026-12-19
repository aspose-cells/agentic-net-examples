// Title: Convert an Excel workbook to HTML with BestFit layout and CSS custom properties for image deduplication using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# export Excel to HTML with PresentationPreference BestFit | Enable CSS custom properties for image deduplication in Aspose.Cells HTML output | C# code sample converting .xlsx to .html using HtmlSaveOptions | How to prevent duplicate images when exporting Excel to HTML with Aspose.Cells | Set ExportImagesAsBase64 false in Aspose.Cells HTML conversion
// Tags: HtmlSaveOptions with PresentationPreference BestFit | EnableCssCustomProperties for image deduplication | Disable ExportImagesAsBase64 in HTML export | C# workbook to HTML conversion using Aspose.Cells | HTML resource folder configuration Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlConversion
{
    // The example loads or creates an Excel workbook, configures HtmlSaveOptions to use PresentationPreference (BestFit), enables CSS custom properties for image deduplication, disables Base64 image embedding, sets up a resource folder for external assets, and saves the workbook as an HTML file with associated resources.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If the user supplies arguments, use them; otherwise fall back to defaults.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.html";

            try
            {
                // Ensure the input file exists. If it does not, create a simple workbook for demo purposes.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");

                    Workbook sampleWorkbook = new Workbook();
                    Worksheet sheet = sampleWorkbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate sample data.
                    cells["A1"].PutValue("Product");
                    cells["B1"].PutValue("Quantity");
                    cells["A2"].PutValue("Apples");
                    cells["B2"].PutValue(120);
                    cells["A3"].PutValue("Bananas");
                    cells["B3"].PutValue(85);
                    cells["A4"].PutValue("Cherries");
                    cells["B4"].PutValue(60);

                    // Insert the same picture twice to demonstrate image deduplication.
                    string demoImagePath = "demo.png";
                    if (File.Exists(demoImagePath))
                    {
                        sheet.Pictures.Add(5, 0, demoImagePath); // First picture
                        sheet.Pictures.Add(7, 2, demoImagePath); // Second picture (same image)
                    }
                    else
                    {
                        Console.WriteLine($"Demo image \"{demoImagePath}\" not found. Skipping picture insertion.");
                    }

                    // Save the sample workbook to the expected input location.
                    sampleWorkbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Load the workbook that will be converted.
                Workbook workbook = new Workbook(inputPath);

                // Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // PresentationPreference = true corresponds to the "BestFit" behaviour
                    // (more beautiful presentation with column widths adjusted to content).
                    PresentationPreference = true,

                    // Enable CSS custom properties for image deduplication.
                    // Identical images will be emitted once and referenced via CSS variables.
                    EnableCssCustomProperties = true,

                    // Export images as separate files to allow deduplication.
                    ExportImagesAsBase64 = false
                };

                // Optional: set a folder for external resources (images, CSS, etc.).
                // This keeps the HTML file tidy and places all assets in a sub‑folder.
                string resourceFolder = Path.Combine(Path.GetDirectoryName(outputPath) ?? string.Empty, "html_resources");
                Directory.CreateDirectory(resourceFolder);
                // Note: HtmlSaveOptions.ImageFolder is not available in all versions; resources will be placed alongside the HTML file.

                // Perform the conversion.
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook \"{inputPath}\" successfully converted to HTML.");
                Console.WriteLine($"HTML file: {outputPath}");
                Console.WriteLine($"Resources (images, CSS) are stored in the same directory as the HTML file.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.Error.WriteLine("An error occurred during the conversion process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
