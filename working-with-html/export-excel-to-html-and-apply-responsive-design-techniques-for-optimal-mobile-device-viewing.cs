// Title: Generate mobile‑responsive HTML from an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export worksheet to HTML with responsive viewport meta tag | How to add mobile‑friendly CSS to HTML saved by Aspose.Cells in .NET | Aspose.Cells HtmlSaveOptions embed images as Base64 and create responsive layout | Convert .xlsx to responsive HTML table using Aspose.Cells C# example | Post‑process Aspose.Cells HTML output to include viewport and media queries
// Tags: Aspose.Cells HtmlSaveOptions for HTML conversion | Base64 image embedding in Aspose.Cells HTML files | add viewport meta element to Aspose.Cells generated HTML | media query styling for Aspose.Cells HTML tables | auto‑fit column widths prior to HTML export with Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using System.Drawing;

namespace ExportExcelToResponsiveHtml
{
    // The C# program ensures an input.xlsx file exists (creating a sample workbook if needed), loads it with Aspose.Cells, and configures HtmlSaveOptions to export only the active worksheet, embed images as Base64, include gridlines, and use UTF‑8 encoding. After saving the workbook as HTML, the code reads the generated file, injects a viewport meta tag and responsive CSS into the <head> section, and writes the enhanced content to a new file, producing a mobile‑optimized HTML representation of the Excel data.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputExcelPath = "input.xlsx";
            const string outputHtmlPath = "output.html";
            const string responsiveHtmlPath = "output_responsive.html";

            try
            {
                // 1. Ensure the input Excel file exists; create a sample if missing.
                if (!File.Exists(inputExcelPath))
                {
                    Console.WriteLine($"Input file \"{inputExcelPath}\" not found. Creating a sample workbook.");

                    Workbook sampleWorkbook = new Workbook();
                    Worksheet sheet = sampleWorkbook.Worksheets[0];

                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Price");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(1.20);
                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(0.80);
                    sheet.Cells["A4"].PutValue("Cherry");
                    sheet.Cells["B4"].PutValue(2.50);

                    Style headerStyle = sampleWorkbook.CreateStyle();
                    headerStyle.Font.IsBold = true;
                    headerStyle.ForegroundColor = Color.LightGray;
                    headerStyle.Pattern = BackgroundType.Solid;
                    sheet.Cells["A1:B1"].SetStyle(headerStyle);

                    sheet.AutoFitColumns(0, 1);
                    sampleWorkbook.Save(inputExcelPath);
                    Console.WriteLine($"Sample workbook saved as \"{inputExcelPath}\".");
                }

                // 2. Load the workbook.
                Workbook workbook = new Workbook(inputExcelPath);
                Console.WriteLine($"Workbook \"{inputExcelPath}\" loaded successfully.");

                // 3. Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true,
                    ExportImagesAsBase64 = true,
                    ExportGridLines = true,
                    ExportWorksheetCSSSeparately = false,
                    Encoding = Encoding.UTF8
                };

                // 4. Save the workbook as HTML.
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Workbook exported to HTML as \"{outputHtmlPath}\".");

                // 5. Post‑process the HTML to inject responsive design elements.
                if (!File.Exists(outputHtmlPath))
                {
                    throw new FileNotFoundException($"Generated HTML file \"{outputHtmlPath}\" not found.");
                }

                string htmlContent = File.ReadAllText(outputHtmlPath);
                int headIndex = htmlContent.IndexOf("<head>", StringComparison.OrdinalIgnoreCase);
                if (headIndex == -1)
                {
                    throw new InvalidOperationException("The generated HTML does not contain a <head> element.");
                }

                string responsiveSnippet = @"
    <meta name=""viewport"" content=""width=device-width, initial-scale=1.0"">
    <style>
        table {
            width: 100% !important;
            border-collapse: collapse;
        }
        td, th {
            word-wrap: break-word;
            padding: 4px !important;
        }
        @media only screen and (max-width: 600px) {
            th, td {
                font-size: 0.9em;
            }
        }
    </style>";

                int insertionPoint = headIndex + "<head>".Length;
                htmlContent = htmlContent.Insert(insertionPoint, responsiveSnippet);

                File.WriteAllText(responsiveHtmlPath, htmlContent);
                Console.WriteLine($"Responsive HTML saved as \"{responsiveHtmlPath}\".");

                Console.WriteLine("Export and responsive enhancement completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
