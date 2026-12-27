using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace WorksheetTabIdValidator
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage:
        ///   WorksheetTabIdValidator.exe <inputWorkbookPath> [outputWorkbookPath]
        /// If the input workbook does not exist, a sample workbook will be created.
        /// The program will apply optional modifications, then validate that no two worksheets share the same TabId.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Resolve input and output file paths
                // -----------------------------------------------------------------
                string inputPath = args.Length > 0 ? args[0] : "SampleInput.xlsx";
                string outputPath = args.Length > 1 ? args[1] : "SampleOutput.xlsx";

                // -----------------------------------------------------------------
                // 2. Load or create workbook
                // -----------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = CreateSampleWorkbook();
                }

                // -----------------------------------------------------------------
                // 3. Apply any modifications (this method can be extended)
                // -----------------------------------------------------------------
                ApplyModifications(workbook);

                // -----------------------------------------------------------------
                // 4. Validate uniqueness of TabId across all worksheets
                // -----------------------------------------------------------------
                var duplicateInfo = FindDuplicateTabIds(workbook);
                if (duplicateInfo.Count == 0)
                {
                    Console.WriteLine("Validation passed: All worksheets have unique TabId values.");
                }
                else
                {
                    Console.WriteLine("Validation failed: Duplicate TabId values detected.");
                    foreach (var kvp in duplicateInfo)
                    {
                        Console.WriteLine($"  TabId {kvp.Key} is used by worksheets: {string.Join(", ", kvp.Value)}");
                    }
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional, based on outputPath)
                // -----------------------------------------------------------------
                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath);
                Console.WriteLine("Save completed.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with two worksheets for demonstration purposes.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            // First sheet already exists (index 0)
            wb.Worksheets[0].Name = "Sheet1";

            // Add a second sheet
            Worksheet sheet2 = wb.Worksheets.Add("Sheet2");

            // Populate some cells so the file is not empty
            wb.Worksheets[0].Cells["A1"].PutValue("Sample Data 1");
            sheet2.Cells["A1"].PutValue("Sample Data 2");

            return wb;
        }

        /// <summary>
        /// Applies sample modifications to the workbook.
        /// This method can be customized to perform any required changes before validation.
        /// For demonstration, it adds a new sheet and intentionally sets a duplicate TabId
        /// to illustrate the validation logic.
        /// </summary>
        private static void ApplyModifications(Workbook wb)
        {
            // Example modification 1: Add a new worksheet
            Worksheet newSheet = wb.Worksheets.Add("NewSheet");
            newSheet.Cells["A1"].PutValue("Added by ApplyModifications");

            // Example modification 2: Set TabId values
            // Ensure the first two sheets have distinct TabIds
            wb.Worksheets[0].TabId = 101;
            wb.Worksheets[1].TabId = 102;

            // Intentionally set the new sheet's TabId to a duplicate value (101) to trigger validation
            // Comment out the following line if you want the validation to pass.
            newSheet.TabId = 101;
        }

        /// <summary>
        /// Scans all worksheets in the workbook and returns a dictionary containing
        /// TabId values that appear more than once. The key is the duplicate TabId,
        /// and the value is a list of worksheet names that share that TabId.
        /// </summary>
        private static Dictionary<int, List<string>> FindDuplicateTabIds(Workbook wb)
        {
            var tabIdMap = new Dictionary<int, List<string>>();
            var duplicates = new Dictionary<int, List<string>>();

            foreach (Worksheet sheet in wb.Worksheets)
            {
                int tabId = sheet.TabId;
                string name = sheet.Name;

                if (!tabIdMap.ContainsKey(tabId))
                {
                    tabIdMap[tabId] = new List<string> { name };
                }
                else
                {
                    tabIdMap[tabId].Add(name);
                    // Record as duplicate if not already stored
                    if (!duplicates.ContainsKey(tabId))
                    {
                        duplicates[tabId] = new List<string>(tabIdMap[tabId]);
                    }
                }
            }

            return duplicates;
        }
    }
}