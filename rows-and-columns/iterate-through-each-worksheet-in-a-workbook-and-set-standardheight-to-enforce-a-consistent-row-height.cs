// Title: Set a uniform default row height for every worksheet in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set same row height for every sheet in a workbook | How to change default row height for all worksheets with Aspose.Cells .NET | C# iterate worksheets and set Cells.StandardHeight property | Batch update row height across multiple Excel sheets using Aspose.Cells | Command‑line tool to adjust row height of an XLSX file in C#
// Tags: Cells.StandardHeight Aspose.Cells | uniform worksheet row height .NET | iterate worksheets set row height | save workbook as Xlsx Aspose.Cells | command‑line row height adjustment C#

using System;
using System.IO;
using Aspose.Cells;

namespace SetStandardRowHeight
{
    // The example loads an XLSX workbook, optionally accepts input path, desired row height (in points), and output path via command‑line arguments, iterates through each worksheet, assigns the specified value to the worksheet's Cells.StandardHeight property to enforce a consistent default row height, and saves the updated workbook.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line arguments:
        /// args[0] – path to the source workbook (default: "input.xlsx").
        /// args[1] – desired row height in points (default: 20.0).
        /// args[2] – path for the output workbook (default: "output.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Default values
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";
            double desiredHeight = 20.0; // points

            // Parse command‑line arguments if supplied
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
                inputPath = args[0];

            if (args.Length > 1 && double.TryParse(args[1], out double parsedHeight))
                desiredHeight = parsedHeight;

            if (args.Length > 2 && !string.IsNullOrWhiteSpace(args[2]))
                outputPath = args[2];

            Console.WriteLine($"Input workbook : {inputPath}");
            Console.WriteLine($"Desired row height (points) : {desiredHeight}");
            Console.WriteLine($"Output workbook : {outputPath}");

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet and set the default row height
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Cells.StandardHeight defines the default row height for the worksheet (in points)
                    sheet.Cells.StandardHeight = desiredHeight;
                    Console.WriteLine($"Set default row height for worksheet \"{sheet.Name}\" to {desiredHeight} points.");
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.Error.WriteLine("An exception occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
