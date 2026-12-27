using System;
using Aspose.Cells;

namespace MoveRangeValidation
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook (or load an existing one)
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate source range H1:H5 with sample data
            for (int row = 0; row < 5; row++)
            {
                worksheet.Cells[row, 7].PutValue($"Source{row + 1}"); // Column 7 = H
            }

            // Populate destination range I1:I5 with some existing data to demonstrate overlap detection
            // Comment out the following line if you want the move to succeed
            worksheet.Cells[2, 8].PutValue("ExistingData"); // I3 (row index 2) now contains data

            // Define source and destination coordinates
            int startRow = 0;          // Row 1 (zero‑based)
            int endRow = 4;            // Row 5
            int sourceCol = 7;         // Column H (zero‑based)
            int destinationCol = 8;    // Column I (zero‑based)

            // Check for overlap in the destination range
            bool overlapDetected = false;
            for (int row = startRow; row <= endRow; row++)
            {
                Cell destCell = worksheet.Cells[row, destinationCol];
                // Consider a cell occupied if it has a non‑null value or a non‑empty string
                if (destCell.Value != null && !string.IsNullOrEmpty(destCell.StringValue))
                {
                    overlapDetected = true;
                    Console.WriteLine($"Overlap detected at destination cell {destCell.Name} (contains \"{destCell.StringValue}\").");
                    break;
                }
            }

            if (overlapDetected)
            {
                Console.WriteLine("Move operation aborted due to overlapping data.");
            }
            else
            {
                // Perform the move: copy each cell then clear the source cell
                for (int row = startRow; row <= endRow; row++)
                {
                    Cell srcCell = worksheet.Cells[row, sourceCol];
                    Cell destCell = worksheet.Cells[row, destinationCol];

                    // Copy value, style, formula, etc.
                    destCell.Copy(srcCell);

                    // Clear the source cell
                    srcCell.PutValue(null);
                }

                Console.WriteLine("Range H1:H5 successfully moved to I1:I5.");
            }

            // Save the workbook to verify the result
            string outputPath = "MoveRangeResult.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
    }
}