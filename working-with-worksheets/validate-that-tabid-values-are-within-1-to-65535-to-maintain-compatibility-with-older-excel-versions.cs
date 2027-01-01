using System;
using System.IO;
using Aspose.Cells;

namespace TabIdValidator
{
    class Program
    {
        // Minimum and maximum allowed TabId values for legacy Excel compatibility
        private const int MinTabId = 1;
        private const int MaxTabId = 65535;

        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output workbook path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: TabIdValidator <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook '{Path.GetFileName(inputPath)}' with {workbook.Worksheets.Count} worksheet(s).");

                // Validate each worksheet's TabId
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    int currentTabId = sheet.TabId;

                    if (currentTabId < MinTabId || currentTabId > MaxTabId)
                    {
                        Console.WriteLine($"[Warning] Worksheet '{sheet.Name}' has invalid TabId {currentTabId} (allowed range: {MinTabId}-{MaxTabId}).");

                        // Choose a new TabId that is guaranteed to be within range and unique.
                        // Here we simply use (i + 1) which is always >=1 and <= worksheet count,
                        // and therefore well within the allowed range.
                        int newTabId = i + 1;
                        sheet.TabId = newTabId;

                        Console.WriteLine($"[Info]    TabId for worksheet '{sheet.Name}' set to {newTabId}.");
                    }
                    else
                    {
                        Console.WriteLine($"[OK] Worksheet '{sheet.Name}' TabId {currentTabId} is within the valid range.");
                    }
                }

                // Save the workbook with corrected TabIds
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}' with corrected TabId values.");

                // Optional verification: reload and display TabIds
                Workbook verificationWorkbook = new Workbook(outputPath);
                Console.WriteLine("Verification after save:");
                for (int i = 0; i < verificationWorkbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = verificationWorkbook.Worksheets[i];
                    Console.WriteLine($"  Worksheet '{sheet.Name}' TabId = {sheet.TabId}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}