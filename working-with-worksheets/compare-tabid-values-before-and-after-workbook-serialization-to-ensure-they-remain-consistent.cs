using System;
using System.IO;
using Aspose.Cells;

namespace TabIdConsistencyCheck
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define a temporary file path for the workbook
            string tempFilePath = Path.Combine(Path.GetTempPath(), "TabIdConsistencyCheck.xlsx");

            try
            {
                // -------------------- Create and configure workbook --------------------
                Workbook originalWorkbook = new Workbook();

                // Ensure there are a few worksheets to test
                // By default a new workbook has one sheet; add two more
                originalWorkbook.Worksheets.Add("SecondSheet");
                originalWorkbook.Worksheets.Add("ThirdSheet");

                // Assign distinct TabId values to each worksheet
                for (int i = 0; i < originalWorkbook.Worksheets.Count; i++)
                {
                    Worksheet ws = originalWorkbook.Worksheets[i];
                    // Example TabId: 1000 + index
                    ws.TabId = 1000 + i;
                    Console.WriteLine($"[Before Save] Worksheet '{ws.Name}' TabId set to {ws.TabId}");
                }

                // Save the workbook to disk
                originalWorkbook.Save(tempFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to: {tempFilePath}\n");

                // -------------------- Load workbook and verify TabId --------------------
                Workbook loadedWorkbook = new Workbook(tempFilePath);

                bool allMatch = true;

                for (int i = 0; i < loadedWorkbook.Worksheets.Count; i++)
                {
                    Worksheet originalWs = originalWorkbook.Worksheets[i];
                    Worksheet loadedWs = loadedWorkbook.Worksheets[i];

                    int originalTabId = originalWs.TabId;
                    int loadedTabId = loadedWs.TabId;

                    Console.WriteLine($"[After Load] Worksheet '{loadedWs.Name}' TabId = {loadedTabId} (original was {originalTabId})");

                    if (originalTabId != loadedTabId)
                    {
                        allMatch = false;
                        Console.WriteLine($"*** MISMATCH DETECTED on sheet '{loadedWs.Name}': original TabId {originalTabId} != loaded TabId {loadedTabId}");
                    }
                }

                // -------------------- Result summary --------------------
                if (allMatch)
                {
                    Console.WriteLine("\nSUCCESS: All Worksheet TabId values are consistent after serialization.");
                }
                else
                {
                    Console.WriteLine("\nFAILURE: One or more Worksheet TabId values changed after serialization.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"\nERROR: An exception occurred - {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up the temporary file if it exists
                if (File.Exists(tempFilePath))
                {
                    try
                    {
                        File.Delete(tempFilePath);
                        Console.WriteLine($"\nTemporary file '{tempFilePath}' deleted.");
                    }
                    catch (Exception cleanupEx)
                    {
                        Console.WriteLine($"\nWARNING: Could not delete temporary file. {cleanupEx.Message}");
                    }
                }
            }
        }
    }
}