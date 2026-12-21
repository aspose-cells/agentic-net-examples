// Title: How to update the existing named range "ReportPeriod" to cells C5:C15 using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# change existing named range to a different cell range | set RefersTo property of a named range to C5:C15 with Aspose.Cells | update named range reference in an Excel workbook using Aspose.Cells .NET | C# code to modify named range 'ReportPeriod' to point to C5:C15 | Aspose.Cells relocate named range in an existing spreadsheet
// Tags: modify named range RefersTo Aspose.Cells | change named range target cells .NET | escape worksheet name Aspose.Cells | save workbook after named range update | C# Aspose.Cells set named range range

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, retrieves the named range "ReportPeriod", builds a sheet‑qualified reference to cells C5:C15 (escaping the sheet name when necessary), assigns this reference to the range's RefersTo property, and saves the modified workbook.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Retrieve the named range "ReportPeriod"
            Name reportPeriodName = workbook.Worksheets.Names["ReportPeriod"];
            if (reportPeriodName == null)
            {
                Console.WriteLine("Error: Named range 'ReportPeriod' does not exist in the workbook.");
                return;
            }

            // Determine the worksheet that the named range should refer to.
            // Here we use the first worksheet; adjust as needed.
            Worksheet targetSheet = workbook.Worksheets[0];
            string sheetName = targetSheet.Name;

            // Escape the sheet name if it contains spaces or special characters
            string escapedSheetName = sheetName.Contains(" ") ? $"'{sheetName}'" : sheetName;

            // Build the new reference string for cells C5:C15
            string newRef = $"{escapedSheetName}!$C$5:$C$15";

            // Update the RefersTo property of the named range
            reportPeriodName.RefersTo = newRef;

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Success: Named range 'ReportPeriod' updated to {newRef} and saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
