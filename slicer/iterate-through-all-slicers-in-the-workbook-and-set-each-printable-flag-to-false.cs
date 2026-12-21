// Title: How to disable printing for all slicers in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set slicer IsPrintable to false for entire workbook | disable slicer printing programmatically with Aspose.Cells .NET | iterate through worksheets and make slicers non‑printable using Aspose.Cells | C# code to turn off slicer print option in Excel file via Aspose | batch update slicer printable flag in Excel workbook with Aspose.Cells
// Tags: Aspose.Cells slicer printable property | programmatic slicer print suppression .NET | Excel workbook slicer iteration C# | non‑printable slicer automation Aspose | set slicer print flag false C#

using System;
using Aspose.Cells;
using Aspose.Cells.Slicers;

namespace SlicerPrintFlagSetter
{
    // Loads an Excel workbook, loops through each worksheet and its slicers, sets the IsPrintable property of every slicer to false, and saves the modified file, with command‑line path handling and error reporting.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output workbook path
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: SlicerPrintFlagSetter <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Iterate through each slicer on the worksheet
                    foreach (Slicer slicer in worksheet.Slicers)
                    {
                        // Set the printable flag to false
                        slicer.IsPrintable = false;
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"All slicers have been set to non‑printable and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
