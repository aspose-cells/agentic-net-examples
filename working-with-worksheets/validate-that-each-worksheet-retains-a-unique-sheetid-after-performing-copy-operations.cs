using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace SheetIdValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and add a few original worksheets.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Worksheet 0 already exists.
            Worksheet sheet1 = workbook.Worksheets[0];
            sheet1.Name = "Original_Sheet1";
            sheet1.Cells["A1"].PutValue("Data in Sheet 1");

            // Add a second worksheet.
            Worksheet sheet2 = workbook.Worksheets.Add("Original_Sheet2");
            sheet2.Cells["A1"].PutValue("Data in Sheet 2");

            // Add a third worksheet.
            Worksheet sheet3 = workbook.Worksheets.Add("Original_Sheet3");
            sheet3.Cells["A1"].PutValue("Data in Sheet 3");

            // -----------------------------------------------------------------
            // 2. Perform copy operations using different APIs.
            // -----------------------------------------------------------------
            // 2a. Copy using AddCopy (creates a new worksheet that is a copy of the source).
            int copy1Idx = workbook.Worksheets.AddCopy(sheet1.Name);
            Worksheet copy1 = workbook.Worksheets[copy1Idx];
            copy1.Name = "Copy_AddCopy_Sheet1";

            int copy2Idx = workbook.Worksheets.AddCopy(sheet2.Name);
            Worksheet copy2 = workbook.Worksheets[copy2Idx];
            copy2.Name = "Copy_AddCopy_Sheet2";

            // 2b. Copy using Worksheet.Copy(sourceSheet) into an existing empty sheet.
            Worksheet copyViaMethod = workbook.Worksheets.Add("Copy_Method_Sheet3");
            copyViaMethod.Copy(sheet3); // copies content but retains its own TabId.

            // -----------------------------------------------------------------
            // 3. Validate that each worksheet has a unique TabId (internal SheetId).
            // -----------------------------------------------------------------
            Console.WriteLine("=== Worksheet TabId (SheetId) Overview ===");
            HashSet<int> seenTabIds = new HashSet<int>();
            bool duplicateFound = false;

            foreach (Worksheet ws in workbook.Worksheets)
            {
                int tabId = ws.TabId;
                Console.WriteLine($"Worksheet \"{ws.Name}\" - TabId: {tabId}");

                if (!seenTabIds.Add(tabId))
                {
                    duplicateFound = true;
                    Console.WriteLine($"*** Duplicate TabId detected: {tabId} on worksheet \"{ws.Name}\" ***");
                }
            }

            if (duplicateFound)
            {
                Console.WriteLine("\nResult: One or more duplicate TabId values were found after copy operations.");
            }
            else
            {
                Console.WriteLine("\nResult: All worksheets retain unique TabId values after copy operations.");
            }

            // -----------------------------------------------------------------
            // 4. Save the workbook for manual inspection (optional).
            // -----------------------------------------------------------------
            string outputPath = "SheetIdValidationResult.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"\nFailed to save workbook: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 5. End of demo.
            // -----------------------------------------------------------------
            Console.WriteLine("\nPress any key to exit...");
            Console.ReadKey();
        }
    }
}