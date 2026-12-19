// Title: Export an Excel workbook to a single HTML file with column headings and separate tables per worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export all worksheets to HTML with headings | How to generate separate HTML tables for each Excel sheet using Aspose.Cells | Save Excel workbook as HTML with column headers enabled in .NET | Aspose.Cells HtmlSaveOptions ExportHeadings example C# | Export multiple Excel sheets to one HTML file using Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExportHeadings | export workbook to HTML separate tables per worksheet | C# Excel to HTML conversion with column headings | single HTML output multiple worksheets Aspose.Cells | HTML save options keep CSS inline Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// Loads an existing Excel file, configures HtmlSaveOptions to include column headings, export every worksheet as its own <table> element, and keep CSS inline, then saves the workbook as a single HTML file while handling missing files and runtime exceptions.
class Program
{
    static void Main()
    {
        // Paths – adjust as needed
        string inputFile = "input.xlsx";
        string outputFile = "output.html";

        try
        {
            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file not found: {inputFile}");
                return;
            }

            // Load the workbook from the input file
            Workbook workbook = new Workbook(inputFile);

            // Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                // Export all worksheets (each will become a separate <table> in the HTML)
                ExportActiveWorksheetOnly = false,

                // Enable column headings (A, B, C …) for each worksheet
                ExportHeadings = true,

                // Keep CSS in the same file (optional, but ensures a single HTML output)
                ExportWorksheetCSSSeparately = false
            };

            // Save the workbook as HTML using the configured options
            workbook.Save(outputFile, htmlOptions);

            Console.WriteLine($"Workbook successfully exported to HTML: {outputFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during the export process:");
            Console.WriteLine(ex.Message);
        }
    }
}
