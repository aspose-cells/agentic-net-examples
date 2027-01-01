// Title: C# – Verify DeleteOptions.UpdateReference Is False Before a Second Column Deletion Using Aspose.Cells
// Common Searches: C# Aspose.Cells check DeleteOptions.UpdateReference before second column delete | how to confirm DeleteOptions.UpdateReference defaults to false in Aspose.Cells | Aspose.Cells example verifying UpdateReference flag prior to another column removal | verify DeleteOptions property value before performing multiple deletions with Aspose.Cells .NET
// Tags: Aspose.Cells DeleteOptions UpdateReference false verification | C# column deletion with DeleteOptions | Aspose.Cells workbook column removal without reference update | DeleteOptions default false example Aspose.Cells | Aspose.Cells multiple column deletions handling references

using System;
using System.IO;
using Aspose.Cells;

namespace DeleteOptionsVerification
{
    // The sample creates a workbook, deletes column B with DeleteOptions.UpdateReference set to true, then instantiates a new DeleteOptions object (default UpdateReference = false) and verifies the flag before deleting the next column, finally saving the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string workbookPath = "SampleDeleteOptions.xlsx";
            const string resultPath = "ResultAfterDeletions.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook with sample data and save it
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Populate some columns with data
                sheet.Cells["A1"].PutValue("Header1");
                sheet.Cells["B1"].PutValue("Header2");
                sheet.Cells["C1"].PutValue("Header3");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue(2);
                sheet.Cells["C2"].PutValue(3);
                sheet.Cells["A3"].PutValue(4);
                sheet.Cells["B3"].PutValue(5);
                sheet.Cells["C3"].PutValue(6);

                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook created and saved to '{workbookPath}'.");

                // ------------------------------------------------------------
                // 2. Load the workbook from disk
                // ------------------------------------------------------------
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: File '{workbookPath}' not found.");
                    return;
                }

                Workbook loadedWorkbook = new Workbook(workbookPath);
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                Console.WriteLine("Workbook loaded successfully.");

                // ------------------------------------------------------------
                // 3. First deletion – UpdateReference = true
                // ------------------------------------------------------------
                Console.WriteLine("\nPerforming first column deletion (UpdateReference = true)...");
                DeleteOptions firstDeleteOptions = new DeleteOptions
                {
                    UpdateReference = true
                };
                loadedSheet.Cells.DeleteColumns(columnIndex: 1, totalColumns: 1, options: firstDeleteOptions);
                Console.WriteLine("First deletion completed.");

                // ------------------------------------------------------------
                // 4. Verify that UpdateReference is FALSE before the second deletion
                // ------------------------------------------------------------
                Console.WriteLine("\nVerifying that UpdateReference is FALSE before the second deletion...");
                DeleteOptions secondDeleteOptions = new DeleteOptions(); // default UpdateReference = false
                Console.WriteLine($"UpdateReference flag set to: {secondDeleteOptions.UpdateReference}");

                if (secondDeleteOptions.UpdateReference != false)
                {
                    Console.WriteLine("Verification failed: UpdateReference is not false.");
                    return;
                }
                Console.WriteLine("Verification succeeded: UpdateReference is false.");

                // ------------------------------------------------------------
                // 5. Second deletion – UpdateReference = false
                // ------------------------------------------------------------
                Console.WriteLine("\nPerforming second column deletion (UpdateReference = false)...");
                // After the first deletion, original column C becomes index 1
                loadedSheet.Cells.DeleteColumns(columnIndex: 1, totalColumns: 1, options: secondDeleteOptions);
                Console.WriteLine("Second deletion completed.");

                // ------------------------------------------------------------
                // 6. Save the modified workbook
                // ------------------------------------------------------------
                loadedWorkbook.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nModified workbook saved to '{resultPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
            finally
            {
                Console.WriteLine("\nProcess completed.");
            }
        }
    }
}
