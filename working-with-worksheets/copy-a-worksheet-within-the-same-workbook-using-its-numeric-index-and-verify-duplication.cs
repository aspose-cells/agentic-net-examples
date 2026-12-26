using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and populate the source worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Access the first worksheet (index 0) and give it a meaningful name.
            Worksheet sourceSheet = workbook.Worksheets[0];
            sourceSheet.Name = "SourceSheet";

            // Fill some sample data.
            sourceSheet.Cells["A1"].PutValue("Header");
            sourceSheet.Cells["B1"].PutValue("Value");
            sourceSheet.Cells["A2"].PutValue("Item1");
            sourceSheet.Cells["B2"].PutValue(123);
            sourceSheet.Cells["A3"].PutValue("Item2");
            sourceSheet.Cells["B3"].PutValue(456);

            // -----------------------------------------------------------------
            // 2. Copy the worksheet using its numeric index.
            // -----------------------------------------------------------------
            // AddCopy returns the index of the newly created worksheet.
            int copiedIndex = workbook.Worksheets.AddCopy(0);
            Worksheet copiedSheet = workbook.Worksheets[copiedIndex];
            copiedSheet.Name = "CopiedSheet";

            // -----------------------------------------------------------------
            // 3. Verify that the copy contains the same data as the source.
            // -----------------------------------------------------------------
            bool identical = true;
            // Compare the range we populated (rows 0‑2, columns 0‑1).
            for (int row = 0; row <= 2; row++)
            {
                for (int col = 0; col <= 1; col++)
                {
                    var srcCell = sourceSheet.Cells[row, col];
                    var dstCell = copiedSheet.Cells[row, col];

                    // Use ToString() for a simple value comparison; null‑safe.
                    string srcVal = srcCell.Value?.ToString() ?? string.Empty;
                    string dstVal = dstCell.Value?.ToString() ?? string.Empty;

                    if (!srcVal.Equals(dstVal, StringComparison.Ordinal))
                    {
                        identical = false;
                        Console.WriteLine(
                            $"Mismatch at {srcCell.Name}: source=\"{srcVal}\" vs copy=\"{dstVal}\"");
                    }
                }
            }

            Console.WriteLine(identical
                ? "Worksheet copied successfully and data matches."
                : "Worksheet copy verification failed.");

            // -----------------------------------------------------------------
            // 4. Save the workbook to disk.
            // -----------------------------------------------------------------
            string outputPath = "WorksheetCopyDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}