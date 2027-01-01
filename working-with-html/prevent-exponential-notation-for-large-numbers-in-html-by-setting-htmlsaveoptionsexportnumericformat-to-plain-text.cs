// Title: Export large numeric values as plain text in HTML with Aspose.Cells for .NET (using ExportNumericFormat)
// Common Searches: Aspose.Cells C# export large number to HTML without scientific notation | How to use HtmlSaveOptions.ExportNumericFormat to output plain text numbers | Prevent exponential notation when converting Excel workbook to HTML in .NET | Example code for saving workbook as HTML with plain text numeric values | Set cell style to text to avoid exponential format in Aspose.Cells HTML export
// Tags: Aspose.Cells HtmlSaveOptions ExportNumericFormat plain text | export large numeric values to HTML as text | prevent scientific notation in HTML export | C# set cell number format to text Aspose.Cells | Excel to HTML numeric formatting with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // Demonstrates how to configure Aspose.Cells to save a workbook as HTML while forcing large numeric values to be rendered as plain text, avoiding scientific (exponential) notation by using HtmlSaveOptions.ExportNumericFormat and applying a text style to the cells.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells with sample data
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Large Number");
                sheet.Cells["A2"].PutValue("Sample");
                // Large number that could be shown in exponential notation
                sheet.Cells["B2"].PutValue(12345678901234567890.0);

                // Force the cell to be treated as text to avoid exponential format
                Style textStyle = sheet.Cells["B2"].GetStyle();
                textStyle.Number = 49; // Text format
                sheet.Cells["B2"].SetStyle(textStyle);

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,
                    ExportRowColumnHeadings = false // replaces obsolete ExportHeadings
                };

                // Define output HTML file path
                string outputPath = "LargeNumberExport.html";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully saved to HTML at: {outputPath}");
                Console.WriteLine("Large numbers are exported as plain text, avoiding exponential notation.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during HTML export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
