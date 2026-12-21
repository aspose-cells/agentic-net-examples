// Title: Generate separate CSS files for each worksheet when converting an Excel workbook to HTML with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells export workbook to HTML with separate CSS per worksheet | How to save Excel as HTML with individual stylesheet files using Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately example in .NET | Create external CSS files for each sheet when converting Excel to HTML in C# | Aspose.Cells HTML export distinct stylesheet per worksheet tutorial
// Tags: Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately | Excel to HTML external stylesheet generation C# | Aspose.Cells HTML export distinct CSS files | C# save workbook as HTML with external CSS | Aspose.Cells separate CSS files per sheet

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample creates a workbook with two worksheets, adds product data and summary formulas, calculates the formulas, and then saves the workbook as HTML using HtmlSaveOptions with ExportWorksheetCSSSeparately set to true and ExportImagesAsBase64 disabled, producing an individual CSS file for each worksheet and separate image files, and lists the generated auxiliary files.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output HTML file
            string outputHtmlPath = Path.Combine(Directory.GetCurrentDirectory(), "WorkbookExport.html");

            // Ensure any previous output files are removed to avoid confusion
            try
            {
                if (File.Exists(outputHtmlPath))
                    File.Delete(outputHtmlPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Could not delete existing HTML file. {ex.Message}");
            }

            // Create a new workbook with sample data in two worksheets
            Workbook workbook = new Workbook();

            // Worksheet 1
            Worksheet sheet1 = workbook.Worksheets[0];
            sheet1.Name = "Products";
            sheet1.Cells["A1"].PutValue("Product");
            sheet1.Cells["B1"].PutValue("Price");
            sheet1.Cells["A2"].PutValue("Apple");
            sheet1.Cells["B2"].PutValue(1.20);
            sheet1.Cells["A3"].PutValue("Banana");
            sheet1.Cells["B3"].PutValue(0.80);

            // Worksheet 2
            Worksheet sheet2 = workbook.Worksheets.Add("Summary");
            sheet2.Cells["A1"].PutValue("Total Items");
            // Set formulas using the Formula property
            sheet2.Cells["B1"].Formula = "=COUNTA(Products!A2:A100)";
            sheet2.Cells["A2"].PutValue("Total Price");
            sheet2.Cells["B2"].Formula = "=SUM(Products!B2:B100)";

            // Calculate formulas so that the summary sheet has actual values
            workbook.CalculateFormula();

            // Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Generate a separate CSS file for each worksheet
                ExportWorksheetCSSSeparately = true,

                // Keep images as separate files instead of Base64 (easier to see the CSS effect)
                ExportImagesAsBase64 = false
                // ResourcesFolder can be set if a custom folder is desired
            };

            try
            {
                // Save the workbook as HTML using the configured options
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Workbook successfully saved to HTML: {outputHtmlPath}");

                // List generated auxiliary files (CSS and images)
                string outputDirectory = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDirectory) && Directory.Exists(outputDirectory))
                {
                    Console.WriteLine("\nGenerated auxiliary files:");
                    foreach (string file in Directory.GetFiles(outputDirectory))
                    {
                        string fileName = Path.GetFileName(file);
                        // Skip the main HTML file itself
                        if (!fileName.Equals(Path.GetFileName(outputHtmlPath), StringComparison.OrdinalIgnoreCase))
                        {
                            Console.WriteLine($" - {fileName}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during HTML export: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
