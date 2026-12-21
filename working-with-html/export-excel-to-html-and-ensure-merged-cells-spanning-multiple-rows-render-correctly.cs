// Title: Export Excel to HTML with proper rowspan/colspan for merged cells using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export worksheet to HTML preserving merged cells | How to keep rowspan and colspan when saving Excel as HTML with Aspose | Generate self‑contained HTML from Excel workbook using Base64 images in Aspose.Cells | C# HtmlSaveOptions settings to render merged cells correctly in HTML | Export only the active worksheet to HTML with grid lines using Aspose.Cells | Auto‑fit rows for merged cells before exporting to HTML with Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions merged cells | C# export Excel to HTML Aspose | HTML rowspan colspan preservation Aspose.Cells | self‑contained HTML with Base64 images Aspose | auto‑fit rows for merged cells Aspose.Cells | export active worksheet only Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlExport
{
    // The sample program loads an existing workbook or creates one with merged cells (B1:C3), auto‑fits the rows, configures HtmlSaveOptions to export only the active worksheet, include grid lines, embed images as Base64, and use a presentation‑friendly layout, then saves the workbook as HTML and verifies that the generated markup contains rowspan or colspan attributes to ensure merged cells render correctly.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputHtmlPath = "output.html";

            try
            {
                // -----------------------------------------------------------------
                // 1. Load or create a workbook
                // -----------------------------------------------------------------
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook with sample data and merged cells
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate some data
                    cells["A1"].PutValue("Header");
                    cells["A2"].PutValue("Row 1");
                    cells["A3"].PutValue("Row 2");
                    cells["A4"].PutValue("Row 3");
                    cells["B1"].PutValue("Merged Cell (Rows 1-3)");
                    cells["C1"].PutValue("Normal Cell");

                    // Merge B1:C3 (spans 3 rows and 2 columns)
                    sheet.Cells.Merge(0, 1, 3, 2); // (firstRow, firstColumn, totalRows, totalColumns)

                    // Auto‑fit rows so that the merged cell height is sufficient
                    sheet.AutoFitRow(0, 0, sheet.Cells.MaxColumn);
                    sheet.AutoFitRow(1, 1, sheet.Cells.MaxColumn);
                    sheet.AutoFitRow(2, 2, sheet.Cells.MaxColumn);
                    sheet.AutoFitRow(3, 3, sheet.Cells.MaxColumn);

                    // Save the sample workbook for reference (optional)
                    workbook.Save("sample_created.xlsx");
                    Console.WriteLine("Created a sample workbook with merged cells and saved as \"sample_created.xlsx\".");
                }

                // -----------------------------------------------------------------
                // 2. Configure HTML save options
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export only the first worksheet (adjust as needed)
                    ExportActiveWorksheetOnly = true,

                    // Export grid lines for better visual fidelity
                    ExportGridLines = true,

                    // Export images as Base64 strings (makes the HTML self‑contained)
                    ExportImagesAsBase64 = true,

                    // Use a presentation‑friendly layout (optional, improves appearance)
                    PresentationPreference = true
                };

                // -----------------------------------------------------------------
                // 3. Perform the export
                // -----------------------------------------------------------------
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Workbook successfully exported to HTML at \"{outputHtmlPath}\".");

                // -----------------------------------------------------------------
                // 4. Verify that the HTML file contains the merged cell markup
                // -----------------------------------------------------------------
                if (File.Exists(outputHtmlPath))
                {
                    string htmlContent = File.ReadAllText(outputHtmlPath);
                    if (htmlContent.Contains("rowspan") || htmlContent.Contains("colspan"))
                    {
                        Console.WriteLine("Verification passed: merged cell attributes (rowspan/colspan) detected in HTML.");
                    }
                    else
                    {
                        Console.WriteLine("Warning: merged cell attributes not found in HTML. Check the save options.");
                    }
                }
                else
                {
                    Console.WriteLine("Error: HTML file was not created.");
                }
            }
            catch (Exception ex)
            {
                // Output full exception details – never hide failures
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
