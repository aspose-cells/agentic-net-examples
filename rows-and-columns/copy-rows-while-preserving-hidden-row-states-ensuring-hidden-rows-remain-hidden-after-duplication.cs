// Title: Copy a range of rows in an Excel worksheet while preserving hidden row states using Aspose.Cells for .NET
// Common Searches: Aspose.Cells copy rows keep hidden rows hidden C# | C# copy Excel rows with hidden row height using Aspose.Cells | How to duplicate rows and retain hidden row visibility in .NET | Preserve hidden row state when copying rows with Aspose.Cells | Copy rows and copy row height (including hidden) in Aspose.Cells C#
// Tags: CopyRows method hidden row handling | row height duplication Aspose.Cells | preserve hidden row state Excel .NET | duplicate rows with SetRowHeight C# | Excel row copy preserving visibility Aspose.Cells

using System;
using Aspose.Cells;

namespace CopyRowsPreserveHiddenState
{
    // The example loads an Excel workbook, uses the Cells.CopyRows method to duplicate a specified range of rows, then copies each source row's height (including zero height for hidden rows) to the destination rows with SetRowHeight, ensuring hidden rows remain hidden, and finally saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Ensure that the input file exists at the specified location.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (you can change the index or name as needed).
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // ------------------------------------------------------------
                // Define the source range (rows to copy) and the destination start row.
                // Row indices are zero‑based.
                // Example: copy rows 2‑4 (indices 1‑3) to start at row 10 (index 9).
                // ------------------------------------------------------------
                int sourceStartRow = 1;      // Row 2
                int rowCount = 3;            // Number of rows to copy (rows 2,3,4)
                int destinationStartRow = 9; // Row 10

                // Validate that the source and destination ranges are within the worksheet bounds.
                int maxRow = cells.MaxDataRow + 1; // MaxDataRow is zero‑based; add 1 for count.
                if (sourceStartRow < 0 || sourceStartRow + rowCount > maxRow + 1000) // allow some extra rows
                {
                    Console.WriteLine("Source rows are out of range.");
                    return;
                }

                // ------------------------------------------------------------
                // Copy rows (data + formatting) using the built‑in CopyRows method.
                // This method does NOT copy row height, so hidden state must be handled separately.
                // ------------------------------------------------------------
                cells.CopyRows(cells, sourceStartRow, destinationStartRow, rowCount);

                // ------------------------------------------------------------
                // Preserve hidden row states by copying the row height.
                // In Aspose.Cells, a hidden row is represented by a height of 0.
                // ------------------------------------------------------------
                for (int i = 0; i < rowCount; i++)
                {
                    int srcRow = sourceStartRow + i;
                    int destRow = destinationStartRow + i;

                    // Get the height of the source row.
                    double srcHeight = cells.GetRowHeight(srcRow);

                    // Apply the same height to the destination row.
                    // If srcHeight is 0, the destination row will also be hidden.
                    cells.SetRowHeight(destRow, srcHeight);
                }

                // ------------------------------------------------------------
                // Save the modified workbook.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Rows copied successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
