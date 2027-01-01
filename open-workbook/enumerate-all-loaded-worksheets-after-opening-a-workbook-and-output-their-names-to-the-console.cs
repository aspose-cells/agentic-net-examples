// Title: List all worksheet names in a loaded Excel workbook and print them to the console using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells how to print each sheet name from a workbook | enumerate worksheet collection in an Excel file with Aspose.Cells .NET | display all worksheet names in console after opening workbook using Aspose.Cells | retrieve worksheet names from a loaded workbook in C# Aspose.Cells | list Excel sheet names programmatically with Aspose.Cells library
// Tags: Aspose.Cells enumerate worksheet collection | C# get Excel sheet names Aspose.Cells | print worksheet names to console .NET | load workbook and list worksheets Aspose.Cells | worksheet collection count Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetEnumerator
{
    // The example loads an Excel workbook (default sample.xlsx or a path supplied via command line), accesses its WorksheetCollection, checks for presence, then writes the total count and each worksheet's Name to the console, with robust error handling for missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            // If a path is supplied as a command‑line argument, use it; otherwise look for "sample.xlsx" in the executable directory.
            string workbookPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.xlsx");

            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: Workbook file not found at \"{workbookPath}\".");
                Console.Error.WriteLine("Place an Excel file named \"sample.xlsx\" in the executable directory or provide a full path as an argument.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(workbookPath);

                // Access the collection of worksheets.
                WorksheetCollection worksheets = workbook.Worksheets;

                // If there are no worksheets, inform the user.
                if (worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook contains no worksheets.");
                    return;
                }

                Console.WriteLine($"Workbook \"{Path.GetFileName(workbookPath)}\" contains {worksheets.Count} worksheet(s):");

                // Enumerate each worksheet and output its name.
                foreach (Worksheet sheet in worksheets)
                {
                    // Worksheet.Name is the display name of the sheet.
                    Console.WriteLine($"- {sheet.Name}");
                }
            }
            catch (Exception ex)
            {
                // Catch any exception thrown by Aspose.Cells or the .NET runtime and display details.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
