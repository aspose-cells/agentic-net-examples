using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet srcSheet = workbook.Worksheets[0];
            Cells srcCells = srcSheet.Cells;

            // Header
            srcCells["A1"].PutValue("Category");
            srcCells["B1"].PutValue("Product");
            srcCells["C1"].PutValue("Price");

            // Data rows
            srcCells["A2"].PutValue("Electronics");
            srcCells["B2"].PutValue("Laptop");
            srcCells["C2"].PutValue(1200);

            srcCells["A3"].PutValue("Clothing");
            srcCells["B3"].PutValue("Shirt");
            srcCells["C3"].PutValue(35);

            srcCells["A4"].PutValue("Electronics");
            srcCells["B4"].PutValue("Phone");
            srcCells["C4"].PutValue(800);

            srcCells["A5"].PutValue("Clothing");
            srcCells["B5"].PutValue("Pants");
            srcCells["C5"].PutValue(50);

            srcCells["A6"].PutValue("Electronics");
            srcCells["B6"].PutValue("Tablet");
            srcCells["C6"].PutValue(400);

            // -----------------------------------------------------------------
            // 2. Apply an AutoFilter on the data range and filter for "Electronics"
            // -----------------------------------------------------------------
            srcSheet.AutoFilter.Range = "A1:C6";
            srcSheet.AutoFilter.Filter(0, "Electronics"); // Column A (zero‑based)
            srcSheet.AutoFilter.Refresh();

            // -----------------------------------------------------------------
            // 3. Determine which rows are visible after filtering
            // -----------------------------------------------------------------
            int firstDataRow = 1; // Skip header (zero‑based)
            int lastDataRow = srcSheet.Cells.MaxDataRow;
            int visibleRowCount = 0;

            for (int row = firstDataRow; row <= lastDataRow; row++)
            {
                if (!srcSheet.Cells.Rows[row].IsHidden)
                {
                    visibleRowCount++;
                }
            }

            Console.WriteLine($"Number of visible rows after filter: {visibleRowCount}");

            // -----------------------------------------------------------------
            // 4. Copy only the visible rows to a new worksheet
            // -----------------------------------------------------------------
            Worksheet destSheet = workbook.Worksheets.Add("VisibleRowsCopy");
            int destRowIndex = 0; // Destination start row
            int maxCol = srcSheet.Cells.MaxDataColumn;

            // Copy the header row (always visible)
            for (int col = 0; col <= maxCol; col++)
            {
                destSheet.Cells[destRowIndex, col].PutValue(srcSheet.Cells[0, col].Value);
            }
            destRowIndex++;

            // Copy each visible data row
            for (int row = firstDataRow; row <= lastDataRow; row++)
            {
                if (!srcSheet.Cells.Rows[row].IsHidden)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        destSheet.Cells[destRowIndex, col].PutValue(srcSheet.Cells[row, col].Value);
                    }
                    destRowIndex++;
                }
            }

            // -----------------------------------------------------------------
            // 5. Verify that only visible rows were duplicated
            // -----------------------------------------------------------------
            int copiedDataRows = destSheet.Cells.MaxDataRow; // zero‑based, includes header
            int expectedRows = visibleRowCount + 1; // +1 for header

            if (copiedDataRows + 1 == expectedRows)
            {
                Console.WriteLine("Verification succeeded: only visible rows were copied.");
            }
            else
            {
                Console.WriteLine($"Verification failed: expected {expectedRows} rows, but found {copiedDataRows + 1} rows.");
            }

            // -----------------------------------------------------------------
            // 6. Save the workbook to inspect the result
            // -----------------------------------------------------------------
            string outputPath = "AutoFilterVisibleRowsCopy.xlsx";

            // Ensure the directory exists (prevents FileNotFoundException)
            string directory = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}