using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsWorksheetSelection
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Demonstrates how to select a worksheet by its name and obtain its Cells collection.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – Path to the Excel file to load.
        /// args[1] (optional) – Name of the worksheet to select.
        /// </param>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Determine input file and worksheet name.
            // -----------------------------------------------------------------
            string workbookPath = args.Length > 0 ? args[0] : "Sample.xlsx";
            string targetSheetName = args.Length > 1 ? args[1] : "DataSheet";

            Console.WriteLine($"Workbook path : {workbookPath}");
            Console.WriteLine($"Target worksheet name : {targetSheetName}");

            // -----------------------------------------------------------------
            // 2. Validate that the workbook file exists.
            // -----------------------------------------------------------------
            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                Environment.Exit(1);
            }

            try
            {
                // -----------------------------------------------------------------
                // 3. Load the workbook.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine("Workbook loaded successfully.");

                // -----------------------------------------------------------------
                // 4. Retrieve the worksheet by name (fallback to first sheet if not found).
                // -----------------------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[targetSheetName];
                if (worksheet == null)
                {
                    Console.Error.WriteLine($"Warning: Worksheet \"{targetSheetName}\" was not found.");
                    if (workbook.Worksheets.Count > 0)
                    {
                        worksheet = workbook.Worksheets[0];
                        Console.WriteLine($"Using first worksheet \"{worksheet.Name}\" instead.");
                    }
                    else
                    {
                        Console.Error.WriteLine("Error: The workbook contains no worksheets.");
                        Environment.Exit(1);
                    }
                }
                else
                {
                    Console.WriteLine($"Worksheet \"{worksheet.Name}\" selected.");
                }

                // -----------------------------------------------------------------
                // 5. Obtain the Cells collection from the selected worksheet.
                // -----------------------------------------------------------------
                Cells cells = worksheet.Cells;
                Console.WriteLine($"Cells collection obtained. Total rows: {cells.MaxDataRow + 1}, Total columns: {cells.MaxDataColumn + 1}");

                // -----------------------------------------------------------------
                // 6. Demonstrate a simple operation on the Cells collection.
                //    - Write a value to cell A1.
                //    - Read the value back and display it.
                // -----------------------------------------------------------------
                const string testCellName = "A1";
                const string testValue = "Hello Aspose.Cells!";
                cells[testCellName].PutValue(testValue);
                Console.WriteLine($"Value \"{testValue}\" written to cell {testCellName}.");

                // Read back the value
                string readBack = cells[testCellName].StringValue;
                Console.WriteLine($"Read back from {testCellName}: \"{readBack}\"");

                // -----------------------------------------------------------------
                // 7. Save the workbook to a new file to verify changes.
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                    Path.GetFileNameWithoutExtension(workbookPath) + "_Modified" + Path.GetExtension(workbookPath));

                workbook.Save(outputPath);
                Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // -----------------------------------------------------------------
                // 8. Catch any unexpected exceptions and report them.
                // -----------------------------------------------------------------
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}