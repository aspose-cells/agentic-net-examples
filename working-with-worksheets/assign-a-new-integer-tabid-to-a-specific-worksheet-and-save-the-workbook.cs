using System;
using Aspose.Cells;

namespace AsposeCellsTabIdDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define default file names (can be overridden via command‑line arguments)
            string outputPath = "WorkbookWithTabId.xlsb";
            int targetWorksheetIndex = 0; // first worksheet
            int newTabId = 107; // example TabId value

            // Parse optional arguments: [outputPath] [worksheetIndex] [tabId]
            try
            {
                if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
                    outputPath = args[0];

                if (args.Length > 1 && int.TryParse(args[1], out int idx))
                    targetWorksheetIndex = idx;

                if (args.Length > 2 && int.TryParse(args[2], out int tab))
                    newTabId = tab;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error parsing arguments: {ex.Message}");
                Console.WriteLine("Using default values.");
            }

            try
            {
                // 1. Create a new workbook (empty XLSB workbook)
                Workbook workbook = new Workbook();

                // 2. Validate worksheet index
                if (targetWorksheetIndex < 0 || targetWorksheetIndex >= workbook.Worksheets.Count)
                {
                    Console.WriteLine($"Worksheet index {targetWorksheetIndex} is out of range. The workbook contains {workbook.Worksheets.Count} worksheet(s).");
                    return;
                }

                // 3. Access the specified worksheet
                Worksheet worksheet = workbook.Worksheets[targetWorksheetIndex];

                // 4. Assign the new TabId
                worksheet.TabId = newTabId;
                Console.WriteLine($"Assigned TabId = {newTabId} to worksheet \"{worksheet.Name}\" (index {targetWorksheetIndex}).");

                // 5. Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");

                // 6. Verify by re‑loading the file and reading the TabId
                Workbook loadedWorkbook = new Workbook(outputPath);
                Worksheet loadedWorksheet = loadedWorkbook.Worksheets[targetWorksheetIndex];
                Console.WriteLine($"Verification: Loaded worksheet \"{loadedWorksheet.Name}\" has TabId = {loadedWorksheet.TabId}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}