// Title: C# utility to list worksheet names that contain query tables in an Excel workbook using Aspose.Cells
// Common Searches: how to get worksheet names with query tables using Aspose.Cells C# | enumerate worksheets that have query tables in a .xlsx file with Aspose.Cells | Aspose.Cells C# find sheets containing query tables | list Excel worksheets containing query tables programmatically in .NET | retrieve names of worksheets with query tables from workbook using Aspose.Cells
// Tags: Aspose.Cells query table worksheet detection | C# enumerate worksheets containing query tables | Excel workbook query table extraction Aspose.Cells | iterate over worksheets to find query tables | retrieve worksheet names for query tables .NET

using System;
using Aspose.Cells;

namespace QueryTableWorksheetLister
{
    // A command‑line C# program that accepts an Excel file path, loads the workbook with Aspose.Cells, iterates through each worksheet, checks the QueryTables collection, and prints the names (and counts) of worksheets that contain one or more query tables. It reports when no such worksheets exist and includes exception handling for robust execution.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Error: No input file specified.");
                Console.WriteLine("Usage: QueryTableWorksheetLister.exe <input_excel_file>");
                return;
            }

            string inputPath = args[0];

            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found – \"{inputPath}\"");
                return;
            }

            try
            {
                // Load the workbook (auto‑detect format)
                Workbook workbook = new Workbook(inputPath);

                // Flag to indicate whether any worksheet with query tables was found
                bool anyFound = false;

                // Iterate through all worksheets in the workbook
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // QueryTables collection is available on Worksheet
                    // If the collection has one or more items, the sheet contains a query table
                    if (sheet.QueryTables != null && sheet.QueryTables.Count > 0)
                    {
                        anyFound = true;
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {sheet.QueryTables.Count} query table(s).");
                    }
                }

                if (!anyFound)
                {
                    Console.WriteLine("No worksheets with query tables were found in the workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                // Optionally output stack trace for debugging
                // Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
