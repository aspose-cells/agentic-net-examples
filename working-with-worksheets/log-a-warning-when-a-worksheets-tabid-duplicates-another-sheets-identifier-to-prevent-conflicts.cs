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
        /// Expects a single argument: path to an existing Excel workbook.
        /// If the file does not exist, a sample workbook with intentional duplicate TabId values is created for demonstration.
        /// The program scans all worksheets and logs a warning for each TabId that appears on more than one sheet.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            try
            {
                string workbookPath = GetWorkbookPath(args);
                Workbook workbook = LoadOrCreateWorkbook(workbookPath);
                ValidateWorksheetTabIds(workbook);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Fatal error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Determines the workbook path from command‑line arguments or uses a default.
        /// </summary>
        private static string GetWorkbookPath(string[] args)
        {
            if (args != null && args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                return args[0];
            }

            // Default path in the current directory
            string defaultPath = Path.Combine(Directory.GetCurrentDirectory(), "SampleWorkbook.xlsx");
            return defaultPath;
        }

        /// <summary>
        /// Loads an existing workbook or creates a new one with duplicate TabId values for demo purposes.
        /// </summary>
        private static Workbook LoadOrCreateWorkbook(string path)
        {
            if (File.Exists(path))
            {
                Console.WriteLine($"Loading workbook from '{path}'.");
                return new Workbook(path);
            }

            Console.WriteLine($"File '{path}' not found. Creating a sample workbook with duplicate TabId values.");

            // Create a new workbook with three worksheets
            Workbook wb = new Workbook();
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "SheetA";

            Worksheet ws2 = wb.Worksheets.Add("SheetB");
            Worksheet ws3 = wb.Worksheets.Add("SheetC");

            // Assign TabId values – intentionally duplicate TabId 101 on SheetA and SheetC
            ws1.TabId = 101;
            ws2.TabId = 102;
            ws3.TabId = 101; // duplicate

            // Save the sample workbook so the user can inspect it later
            wb.Save(path);
            Console.WriteLine($"Sample workbook saved to '{path}'.");
            return wb;
        }

        /// <summary>
        /// Checks all worksheets for duplicate TabId values and logs warnings.
        /// </summary>
        private static void ValidateWorksheetTabIds(Workbook workbook)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            WorksheetCollection sheets = workbook.Worksheets;
            var tabIdMap = new Dictionary<int, List<string>>();

            // Build a map of TabId -> list of worksheet names
            foreach (Worksheet sheet in sheets)
            {
                int tabId = sheet.TabId;
                if (!tabIdMap.TryGetValue(tabId, out List<string> list))
                {
                    list = new List<string>();
                    tabIdMap[tabId] = list;
                }
                list.Add(sheet.Name);
            }

            bool duplicatesFound = false;

            // Report any TabId that appears on more than one sheet
            foreach (var kvp in tabIdMap)
            {
                if (kvp.Value.Count > 1)
                {
                    duplicatesFound = true;
                    Console.WriteLine($"WARNING: TabId {kvp.Key} is duplicated on worksheets: {string.Join(", ", kvp.Value)}");
                }
            }

            if (!duplicatesFound)
            {
                Console.WriteLine("No duplicate TabId values detected. All worksheets have unique identifiers.");
            }
        }
    }
}