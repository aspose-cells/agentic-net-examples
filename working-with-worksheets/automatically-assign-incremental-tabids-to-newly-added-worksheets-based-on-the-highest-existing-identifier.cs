using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace TabIdAssignmentDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Create or load a workbook
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook (no input file found).");
            }

            WorksheetCollection sheets = workbook.Worksheets;

            // Determine the highest existing TabId
            int maxTabId = 0;
            if (sheets.Count > 0)
            {
                try
                {
                    maxTabId = sheets
                        .Cast<Worksheet>()
                        .Select(ws => ws.TabId)
                        .DefaultIfEmpty(0)
                        .Max();
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error while calculating max TabId: {ex.Message}");
                    return;
                }
            }
            Console.WriteLine($"Current maximum TabId: {maxTabId}");

            // Example: add three new worksheets and assign incremental TabIds
            for (int i = 1; i <= 3; i++)
            {
                int newIndex = sheets.Add();
                Worksheet newSheet = sheets[newIndex];
                newSheet.Name = $"NewSheet{i}";
                newSheet.TabId = ++maxTabId; // Increment and assign

                // Put some sample data to visualize the sheet
                newSheet.Cells["A1"].PutValue($"This is {newSheet.Name}");
                newSheet.Cells["A2"].PutValue($"Assigned TabId: {newSheet.TabId}");

                Console.WriteLine($"Added worksheet \"{newSheet.Name}\" with TabId {newSheet.TabId}");
            }

            // Save the workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }

            // Verify TabIds after saving (optional reload)
            try
            {
                Workbook verifyWorkbook = new Workbook(outputPath);
                Console.WriteLine("Verification of TabIds after reload:");
                foreach (Worksheet ws in verifyWorkbook.Worksheets)
                {
                    Console.WriteLine($"Worksheet \"{ws.Name}\" - TabId: {ws.TabId}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Verification failed: {ex.Message}");
            }
        }
    }
}