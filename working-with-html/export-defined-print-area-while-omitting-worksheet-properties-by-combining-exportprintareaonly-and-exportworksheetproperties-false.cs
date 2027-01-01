// Title: Export a specific print area to HTML without worksheet properties using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export only the defined print area to HTML | How to save an Excel workbook as HTML without worksheet properties using Aspose.Cells | Configure HtmlSaveOptions to hide gridlines and headings in Aspose.Cells | Set print area A1:C5 and export it as HTML with Aspose.Cells .NET | Example of exporting a workbook with print area only and no worksheet metadata in C#
// Tags: HtmlSaveOptions ExportPrintAreaOnly true | ExportWorksheetProperties false Aspose.Cells | HTML export of specific print area | disable gridlines and headings Aspose.Cells | C# Aspose.Cells HTML workbook export

using System;
using Aspose.Cells;

namespace ExportPrintAreaDemo
{
    // The sample creates a workbook, fills cells A1:D10, defines a print area (A1:C5), and uses HtmlSaveOptions with ExportPrintAreaOnly set to true and ExportWorksheetProperties set to false (also disabling gridlines and headings) to save only that range as an HTML file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output HTML file
            string outputHtmlPath = "PrintAreaOnly.html";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // Populate some sample data (A1:D10)
            for (int row = 0; row < 10; row++)
            {
                for (int col = 0; col < 4; col++)
                {
                    sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Define a print area (e.g., A1:C5)
            sheet.PageSetup.PrintArea = "A1:C5";

            // Configure HTML save options:
            // - ExportPrintAreaOnly = true  => only the defined print area will be exported.
            // - ExportWorksheetProperties = false => worksheet properties (like gridlines, headings, etc.) will be omitted.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
            htmlOptions.ExportPrintAreaOnly = true;
            htmlOptions.ExportWorksheetProperties = false;

            // Optional: you can also control other aspects, e.g., whether to export gridlines or headings
            htmlOptions.ExportGridLines = false;
            htmlOptions.ExportHeadings = false;

            // Save the workbook to HTML using the configured options
            workbook.Save(outputHtmlPath, htmlOptions);

            Console.WriteLine($"Workbook has been saved to '{outputHtmlPath}' with only the defined print area exported and worksheet properties omitted.");
        }
    }
}
