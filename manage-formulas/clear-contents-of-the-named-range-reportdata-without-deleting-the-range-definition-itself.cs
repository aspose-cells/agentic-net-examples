// Title: Clear the contents of a specific named range in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# clear data in a named range without deleting the range | How to use Worksheets.GetRangeByName to clear cell values while keeping formatting | Remove values from Excel named range 'ReportData' using Aspose.Cells .NET | C# code to clear contents of a named range and save workbook with Aspose.Cells | Preserve named range definition while clearing its contents in Aspose.Cells
// Tags: Aspose.Cells ClearContents method for named ranges | GetRangeByName API clear values C# | retain named range definition Aspose.Cells | clear cell values preserving formatting Aspose.Cells | modify Excel named range contents .NET

using System;
using System.IO;
using Aspose.Cells;

namespace ClearNamedRange
{
    // The example loads an Excel file, obtains the named range "ReportData" via Worksheets.GetRangeByName, calls ClearContents to erase cell values while keeping formatting and the range definition, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths (can be overridden via command‑line arguments)
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Retrieve the named range "ReportData"
                // GetRangeByName returns null if the name does not exist
                Aspose.Cells.Range reportDataRange = workbook.Worksheets.GetRangeByName("ReportData");

                if (reportDataRange == null)
                {
                    Console.WriteLine("Named range 'ReportData' was not found in the workbook.");
                }
                else
                {
                    // Clear only the contents, preserving formatting and the range definition
                    reportDataRange.ClearContents();
                    Console.WriteLine("Contents of the named range 'ReportData' have been cleared.");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
