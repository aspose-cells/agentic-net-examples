// Title: C# – Hide rows 21‑25 in an Excel worksheet and export the sheet as PDF using Aspose.Cells
// Common Searches: Aspose.Cells C# hide rows 21 to 25 before converting to PDF | How to hide a specific row range in Excel with Aspose.Cells and generate PDF | C# code to hide rows in a workbook and save as PDF using Aspose.Cells | Export Excel to PDF while keeping certain rows hidden with Aspose.Cells .NET | Set PageLayout view in Aspose.Cells so hidden rows are reflected in PDF output
// Tags: hide row range Aspose.Cells C# | export worksheet to PDF Aspose.Cells | set worksheet view PageLayout Aspose.Cells | convert Excel to PDF with hidden rows .NET | Aspose.Cells hide rows before PDF conversion

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, hides rows 21‑25 on the first worksheet, switches the view to PageLayout, and saves the workbook as a PDF file using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.pdf";

        // Validate input file existence
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the input file
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (adjust index if needed)
            Worksheet sheet = workbook.Worksheets[0];

            // Hide rows 21‑25 (zero‑based indices 20‑24)
            for (int rowIndex = 20; rowIndex <= 24; rowIndex++)
            {
                // Hide the row using Cells collection
                sheet.Cells.HideRow(rowIndex);
            }

            // Set view type to Page Layout so hidden rows are reflected in PDF
            sheet.ViewType = ViewType.PageLayoutView;

            // Save the workbook as PDF
            workbook.Save(outputPath, SaveFormat.Pdf);

            Console.WriteLine($"Successfully saved PDF to \"{outputPath}\" with rows 21‑25 hidden.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
