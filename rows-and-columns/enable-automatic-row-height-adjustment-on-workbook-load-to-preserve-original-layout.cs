// Title: Auto‑fit all row heights automatically when loading an Excel workbook with Aspose.Cells for .NET
// Common Searches: c# how to auto fit rows after loading an xlsx using Aspose.Cells | asp.net preserve original row height layout when opening Excel file with Aspose.Cells | apply AutoFitRows to every worksheet on workbook load in C# | adjust Excel row heights based on content during workbook import using Aspose.Cells | auto adjust row height on workbook open with Aspose.Cells .NET
// Tags: Aspose.Cells AutoFitRows method | auto adjust row height on workbook load | preserve original row layout Excel .NET | apply AutoFitRows to all worksheets | load workbook and auto fit rows C#

using System;
using Aspose.Cells;

namespace AutoFitRowsOnLoad
{
    // The example loads an XLSX workbook with Aspose.Cells, iterates through each worksheet, calls AutoFitRows() to automatically adjust every row's height according to its content, and saves the updated file, ensuring the original layout is retained.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: AutoFitRowsOnLoad.exe <inputFilePath> <outputFilePath>");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];

                // Ensure the input file exists
                if (!System.IO.File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook with default load options.
                // LoadOptions can be customized if needed (e.g., for password-protected files).
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // Iterate through each worksheet and auto‑fit all rows.
                // AutoFitRows() adjusts the height of every row based on its content.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // AutoFitRows(startRow, totalRows) can be used for a specific range.
                    // Calling without parameters fits all rows in the sheet.
                    sheet.AutoFitRows();
                }

                // Save the modified workbook.
                // The format is inferred from the file extension; SaveFormat.Xlsx is used explicitly here.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook processed successfully. Output saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display a meaningful message.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
