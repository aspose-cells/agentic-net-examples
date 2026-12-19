// Title: Export an Excel workbook to HTML without worksheet properties using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# save workbook as HTML without worksheet properties | how to disable ExportWorksheetProperties when converting Excel to HTML | C# generate HTML from Excel file without sheet metadata using Aspose | remove worksheet properties from HTML output with Aspose.Cells | save Excel as clean HTML using Aspose.Cells HtmlSaveOptions
// Tags: Aspose.Cells HtmlSaveOptions ExportWorksheetProperties | C# export Excel to HTML without sheet metadata | disable worksheet properties in HTML export | Aspose.Cells save workbook as HTML | HTML export options for Excel .NET

using System;
using Aspose.Cells;

// The example loads an Excel workbook, configures HtmlSaveOptions with ExportWorksheetProperties set to false, and saves the file as HTML, producing output that omits worksheet properties.
class Program
{
    static void Main()
    {
        try
        {
            // Path to the source Excel file. Adjust as needed.
            string inputFile = "input.xlsx";

            // Path where the HTML file will be saved.
            string outputFile = "output.html";

            // Load the workbook from the Excel file.
            Workbook workbook = new Workbook(inputFile);

            // Create HTML save options.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);

            // Omit worksheet properties from the generated HTML.
            htmlOptions.ExportWorksheetProperties = false;

            // Save the workbook as HTML using the configured options.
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
