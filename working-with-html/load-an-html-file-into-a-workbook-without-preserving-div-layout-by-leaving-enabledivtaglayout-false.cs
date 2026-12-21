// Title: Load an HTML file into an Aspose.Cells workbook without preserving DIV layout using C#
// Common Searches: C# load html file into Aspose.Cells workbook without preserving div layout | Aspose.Cells HtmlLoadOptions default settings ignore div tags when converting HTML to XLSX | How to convert HTML to Excel in C# while disabling div tag layout with Aspose.Cells | Import HTML into a workbook with Aspose.Cells and keep only table structure | Aspose.Cells C# example for HTML import without div layout preservation
// Tags: HtmlLoadOptions default behavior Aspose.Cells | EnableDivTagLayout property false Aspose.Cells | HTML import options for workbook creation Aspose.Cells | C# Aspose.Cells import HTML ignoring DIV structure | Excel file generation from HTML using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlLoadExample
{
    // The example verifies the input HTML file, creates a default HtmlLoadOptions instance (leaving EnableDivTagLayout false), loads the HTML into an Aspose.Cells Workbook, and saves the workbook as an XLSX file, handling any load or save errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input HTML file and output Excel file paths.
            string inputHtmlPath = "input.html";
            string outputExcelPath = "output.xlsx";

            // Verify that the input HTML file exists.
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: The input HTML file was not found at path: {inputHtmlPath}");
                return;
            }

            // Create HtmlLoadOptions. The default behavior does not preserve DIV layout,
            // which satisfies the requirement of leaving EnableDivTagLayout false.
            HtmlLoadOptions htmlLoadOptions = new HtmlLoadOptions();

            Workbook workbook;
            try
            {
                // Load the HTML file into a Workbook using the specified options.
                workbook = new Workbook(inputHtmlPath, htmlLoadOptions);
                Console.WriteLine("HTML file loaded successfully into a workbook.");
            }
            catch (Exception loadEx)
            {
                Console.WriteLine($"Error loading HTML file: {loadEx.Message}");
                return;
            }

            try
            {
                // Save the workbook to an Excel file (XLSX format).
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputExcelPath}");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Error saving workbook: {saveEx.Message}");
            }
        }
    }
}
