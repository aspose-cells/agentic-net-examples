using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookMergeVerification
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -------------------------------------------------
                // Step 1: Create the first workbook with 2 sheets
                // -------------------------------------------------
                Workbook wbFirst = new Workbook(); // contains one default sheet
                wbFirst.Worksheets[0].Name = "First_Sheet_1";
                wbFirst.Worksheets.Add("First_Sheet_2"); // now total 2 sheets

                int firstCount = wbFirst.Worksheets.Count;
                Console.WriteLine($"First workbook created with {firstCount} worksheets.");

                // -------------------------------------------------
                // Step 2: Create the second workbook with 3 sheets
                // -------------------------------------------------
                Workbook wbSecond = new Workbook(); // contains one default sheet
                wbSecond.Worksheets[0].Name = "Second_Sheet_1";
                wbSecond.Worksheets.Add("Second_Sheet_2");
                wbSecond.Worksheets.Add("Second_Sheet_3"); // now total 3 sheets

                int secondCount = wbSecond.Worksheets.Count;
                Console.WriteLine($"Second workbook created with {secondCount} worksheets.");

                // -------------------------------------------------
                // Step 3: Combine the second workbook into the first
                // -------------------------------------------------
                // Expected total worksheets after combination
                int expectedTotal = firstCount + secondCount;

                // Combine method merges all worksheets from the source workbook
                wbFirst.Combine(wbSecond);

                // -------------------------------------------------
                // Step 4: Verify the worksheet count after merge
                // -------------------------------------------------
                int actualTotal = wbFirst.Worksheets.Count;

                Console.WriteLine($"Expected total worksheets after merge: {expectedTotal}");
                Console.WriteLine($"Actual total worksheets after merge:   {actualTotal}");

                if (actualTotal == expectedTotal)
                {
                    Console.WriteLine("Verification passed: The merged workbook contains the expected number of worksheets.");
                }
                else
                {
                    Console.WriteLine("Verification failed: Worksheet count mismatch.");
                }

                // Optional: Save the merged workbook for visual inspection
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "MergedWorkbook.xlsx");
                wbFirst.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}