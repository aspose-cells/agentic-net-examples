// Title: Export Excel workbook to HTML with a styled title header using Aspose.Cells for .NET
// Common Searches: how to add a custom HTML header containing the workbook title when exporting Excel to HTML with Aspose.Cells in C# | Aspose.Cells C# example to insert a div after the <body> tag in generated HTML | C# save Excel worksheet as HTML and prepend a title bar using Aspose.Cells | using HtmlSaveOptions to export only the active worksheet and add a custom header | memory stream technique for modifying Aspose.Cells HTML output before writing to file
// Tags: Aspose.Cells HTML export with custom header | C# inject div into Aspose.Cells generated HTML | HtmlSaveOptions export active worksheet only | memory stream manipulation for Aspose.Cells HTML output | add workbook title to exported HTML file

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlWithHeader
{
    // The sample creates a workbook, builds a styled HTML <div> that displays the workbook title, configures HtmlSaveOptions, saves the workbook to a memory stream as HTML, inserts the custom header immediately after the opening <body> tag (or prepends it if the tag is missing), and writes the final HTML to disk.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output HTML file path.
            string outputHtmlPath = "ExportedWorkbook.html";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                sheet.Cells["A1"].PutValue("Sales Report 2024");
                sheet.Cells["A2"].PutValue("Region");
                sheet.Cells["B2"].PutValue("Q1");
                sheet.Cells["C2"].PutValue("Q2");
                sheet.Cells["D2"].PutValue("Q3");
                sheet.Cells["E2"].PutValue("Q4");

                sheet.Cells["A3"].PutValue("North");
                sheet.Cells["B3"].PutValue(12000);
                sheet.Cells["C3"].PutValue(15000);
                sheet.Cells["D3"].PutValue(13000);
                sheet.Cells["E3"].PutValue(17000);

                sheet.Cells["A4"].PutValue("South");
                sheet.Cells["B4"].PutValue(10000);
                sheet.Cells["C4"].PutValue(11000);
                sheet.Cells["D4"].PutValue(11500);
                sheet.Cells["E4"].PutValue(14000);

                // ------------------------------------------------------------
                // 2. Define a custom HTML header containing the workbook title.
                // ------------------------------------------------------------
                string workbookTitle = "Sales Report 2024";
                string customHeaderHtml = $"<div style=\"text-align:center; margin-bottom:20px; font-family:Arial,Helvetica,sans-serif; font-size:24px; font-weight:bold;\">{workbookTitle}</div>";

                // ------------------------------------------------------------
                // 3. Configure HtmlSaveOptions (without custom header property).
                // ------------------------------------------------------------
                HtmlSaveOptions saveOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true,
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true
                };

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputHtmlPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // ------------------------------------------------------------
                // 4. Save the workbook to a memory stream, inject the custom header, then write to file.
                // ------------------------------------------------------------
                string finalHtml;
                using (MemoryStream ms = new MemoryStream())
                {
                    workbook.Save(ms, saveOptions);
                    ms.Position = 0;
                    using (StreamReader reader = new StreamReader(ms))
                    {
                        string htmlContent = reader.ReadToEnd();

                        // Insert the custom header after the opening <body> tag if present; otherwise prepend.
                        int bodyIndex = htmlContent.IndexOf("<body>", StringComparison.OrdinalIgnoreCase);
                        if (bodyIndex >= 0)
                        {
                            int insertPos = bodyIndex + "<body>".Length;
                            finalHtml = htmlContent.Insert(insertPos, customHeaderHtml);
                        }
                        else
                        {
                            finalHtml = customHeaderHtml + htmlContent;
                        }
                    }
                }

                File.WriteAllText(outputHtmlPath, finalHtml);

                Console.WriteLine($"Workbook successfully exported to HTML file: {Path.GetFullPath(outputHtmlPath)}");
                Console.WriteLine("Custom HTML header was inserted and contains the workbook title.");
            }
            catch (Exception ex)
            {
                // Handle any runtime errors (e.g., licensing, I/O).
                Console.Error.WriteLine("An error occurred while exporting the workbook to HTML:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
