// Title: How to delete all sparklines from the active worksheet of an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: c# code to delete all sparklines in an Excel workbook with Aspose.Cells | how to clear sparkline groups on the active worksheet using Aspose.Cells .NET | programmatically remove sparklines from a .xlsx file with Aspose.Cells | Aspose.Cells example for clearing all sparklines in a worksheet | remove sparkline groups from active sheet in C# Aspose.Cells
// Tags: Aspose.Cells sparkline groups clear method | purge worksheet sparklines .NET | excel sparkline removal using Aspose.Cells | clear sparklines via Aspose.Cells API | workbook sparkline group purge Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RemoveSparklinesDemo
{
    // // Loads an Excel workbook, clears all SparklineGroups from the active worksheet, and saves the modified file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input Excel file path and output Excel file path
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: RemoveSparklinesDemo <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the input file
                Workbook workbook = new Workbook(inputPath);

                // Get the active worksheet (first worksheet is considered active for this demo)
                Worksheet worksheet = workbook.Worksheets[workbook.Worksheets.ActiveSheetIndex];

                // Remove all sparkline groups (which also removes all sparklines)
                worksheet.SparklineGroups.Clear();

                // Save the modified workbook to the output path
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"All sparklines have been removed and the workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
