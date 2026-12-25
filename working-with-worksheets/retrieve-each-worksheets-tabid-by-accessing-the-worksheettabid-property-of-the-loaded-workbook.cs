using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetTabIdRetriever
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path.
            // If a path is supplied as the first command‑line argument, use it; otherwise use a default file name.
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The workbook file '{workbookPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(workbookPath);

                // Ensure the workbook contains at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                Console.WriteLine($"Workbook '{Path.GetFileName(workbookPath)}' contains {workbook.Worksheets.Count} worksheet(s).");
                Console.WriteLine();

                // Iterate through each worksheet and retrieve its TabId.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Worksheet.TabId is an integer that uniquely identifies the sheet internally.
                    int tabId = sheet.TabId;
                    Console.WriteLine($"Worksheet Name: \"{sheet.Name}\", Index: {sheet.Index}, TabId: {tabId}");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.Error.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}