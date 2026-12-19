// Title: Export an Excel worksheet to HTML with gridlines and cell comments using Aspose.Cells for .NET (C#)
// Common Searches: how to export an Excel worksheet to HTML with gridlines and comments using Aspose.Cells in C# | Aspose.Cells C# HtmlSaveOptions to include gridlines and cell comments | save workbook as HTML with embedded images and comments Aspose.Cells .NET | C# generate HTML from Excel preserving gridlines and cell notes | export only active worksheet to HTML with Aspose.Cells and show comments
// Tags: Aspose.Cells HtmlSaveOptions ExportGridLines | Aspose.Cells export cell comments to HTML | C# export worksheet to HTML with embedded images | Aspose.Cells ExportActiveWorksheetOnly setting | Aspose.Cells HTML export preserving gridlines

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorksheetToHtml
{
    // This example creates a workbook, adds sample data and cell comments, configures HtmlSaveOptions to export gridlines, embed images as Base64, and limit output to the active worksheet, then saves the worksheet as an HTML file that displays both gridlines and comments.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define output HTML file path
                string outputHtmlPath = "WorksheetWithGridlinesAndComments.html";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data
                worksheet.Cells["A1"].PutValue("Product");
                worksheet.Cells["B1"].PutValue("Price");
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["B2"].PutValue(1.25);
                worksheet.Cells["A3"].PutValue("Banana");
                worksheet.Cells["B3"].PutValue(0.80);
                worksheet.Cells["A4"].PutValue("Cherry");
                worksheet.Cells["B4"].PutValue(2.50);

                // Add comments to cells (Aspose.Cells requires creating the comment then setting its properties)
                int commentIndexA2 = worksheet.Comments.Add("A2");
                Comment commentA2 = worksheet.Comments[commentIndexA2];
                commentA2.Author = "Analyst";
                commentA2.Note = "Best-selling fruit";

                int commentIndexB3 = worksheet.Comments.Add("B3");
                Comment commentB3 = worksheet.Comments[commentIndexB3];
                commentB3.Author = "Analyst";
                commentB3.Note = "Seasonal discount applied";

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,               // Include gridlines in the HTML output
                    ExportActiveWorksheetOnly = true,     // Export only the active worksheet
                    ExportImagesAsBase64 = true           // Embed images as Base64 strings
                };

                // Save the workbook as HTML
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine("Worksheet successfully exported to HTML with gridlines and comments:");
                Console.WriteLine($"   {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the worksheet to HTML:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
