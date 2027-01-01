using System;
using Aspose.Cells;

namespace WorksheetCopyDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (or load an existing one)
                Workbook workbook = new Workbook();

                // Access the first worksheet (index 0) and add some sample data
                Worksheet originalSheet = workbook.Worksheets[0];
                originalSheet.Name = "OriginalSheet";
                originalSheet.Cells["A1"].PutValue("This is the original worksheet");
                originalSheet.Cells["B2"].PutValue(12345);

                // Add a copy of the original worksheet.
                // AddCopy returns the index of the newly created copy (added at the end of the collection).
                int copiedSheetIndex = workbook.Worksheets.AddCopy(0);
                Worksheet copiedSheet = workbook.Worksheets[copiedSheetIndex];
                copiedSheet.Name = "CopiedSheet";

                // Move the copied sheet so that it appears directly after the original sheet.
                // The desired index is original index + 1.
                int targetIndex = originalSheet.Index + 1;
                copiedSheet.MoveTo(targetIndex);

                // Verify the order of worksheets
                Console.WriteLine("Worksheet order after copy and reposition:");
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Console.WriteLine($"Index {i}: {workbook.Worksheets[i].Name}");
                }

                // Save the workbook to a file
                string outputPath = "WorksheetCopyInserted.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}