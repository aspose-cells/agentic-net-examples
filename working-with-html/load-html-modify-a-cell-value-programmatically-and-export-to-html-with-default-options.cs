// Title: Load an HTML file, modify a cell, and export to HTML with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells load HTML workbook and edit a cell | How to change cell A1 in an HTML workbook using Aspose.Cells for .NET | Save a modified workbook as HTML with default HtmlSaveOptions in C# | Aspose.Cells example: read HTML, update a cell, and write HTML output | Auto‑fit rows and columns after editing an HTML workbook with Aspose.Cells
// Tags: html workbook loading Aspose.Cells C# | cell A1 update Aspose.Cells | default HtmlSaveOptions usage | auto fit rows columns Aspose.Cells | html to workbook conversion Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsHtmlDemo
{
    // The sample verifies the input HTML file, loads it into an Aspose.Cells Workbook, updates cell A1 on the first worksheet, auto‑fits the first row and column, and then saves the workbook back to HTML using the default HtmlSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file names (relative to the executable directory)
            string inputHtmlPath = "input.html";
            string outputHtmlPath = "output.html";

            // Verify that the input HTML file exists
            if (!System.IO.File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: The input file \"{inputHtmlPath}\" was not found.");
                return;
            }

            try
            {
                // Load the HTML file into a Workbook object.
                // Aspose.Cells automatically detects the format based on the file extension.
                Workbook workbook = new Workbook(inputHtmlPath);

                // Ensure there is at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: No worksheets were loaded from the HTML file.");
                    return;
                }

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Modify a specific cell value. Here we change cell A1.
                // If the cell already contains data, it will be overwritten.
                sheet.Cells["A1"].PutValue("Modified by Aspose.Cells");

                // Optionally, you can autofit the row/column to see the change clearly.
                sheet.AutoFitColumn(0); // Column A
                sheet.AutoFitRow(0);    // Row 1

                // Save the workbook back to HTML using default options.
                // The SaveFormat.Html overload uses default HtmlSaveOptions internally.
                workbook.Save(outputHtmlPath, SaveFormat.Html);

                Console.WriteLine($"Successfully modified the workbook and saved to \"{outputHtmlPath}\".");
            }
            catch (Exception ex)
            {
                // Output any exception details to aid debugging.
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
