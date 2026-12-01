// Title: How to move a range of cells (E5:G10) to J5 while preserving formulas and styles using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# move cells E5:G10 to J5 preserving formulas | copy Excel range with formulas to another area using Aspose.Cells .NET | programmatically shift a block of cells and retain formulas in Aspose.Cells | C# Aspose.Cells example for moving a range and clearing the source cells | preserve cell styles when relocating a range with Aspose.Cells
// Tags: cell range relocation with formula copy Aspose.Cells | CellArea offset based range copy .NET | retain cell formatting during range move Aspose.Cells | clear source cells after range relocation C# | Excel block transfer example using Aspose.Cells API

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a workbook, fills the source range E5:G10 with numeric values and relative formulas, computes row and column offsets, manually copies each cell's value, formula, and style to the destination range J5:L10, clears the original cells to achieve a true move, and saves the resulting workbook as MovedRange.xlsx.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate the source range E5:G10 with sample data and formulas
            // Column E: simple numeric values 1..6
            for (int row = 4; row <= 9; row++) // zero‑based index (E5 is row 4, column 4)
            {
                cells[row, 4].PutValue(row - 3); // E5=1, E6=2, ... E10=6
            }

            // Column F: formula =E5*2 (relative reference)
            for (int row = 4; row <= 9; row++)
            {
                cells[row, 5].Formula = $"=E{row + 1}*2";
            }

            // Column G: formula =F5+E5 (relative reference)
            for (int row = 4; row <= 9; row++)
            {
                cells[row, 6].Formula = $"=F{row + 1}+E{row + 1}";
            }

            // Save the original workbook (optional, for verification)
            string originalPath = "Original.xlsx";
            try
            {
                workbook.Save(originalPath);
                Console.WriteLine($"Saved original workbook to {Path.GetFullPath(originalPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save original workbook: {ex.Message}");
            }

            // Define the source area (E5:G10)
            CellArea sourceArea = new CellArea
            {
                StartRow = 4,   // E5
                StartColumn = 4,
                EndRow = 9,     // E10
                EndColumn = 6
            };

            // Destination start cell J5 (row 4, column 9)
            int destRow = 4;
            int destColumn = 9;

            // Calculate offsets
            int rowOffset = destRow - sourceArea.StartRow;
            int colOffset = destColumn - sourceArea.StartColumn;

            // Copy the range manually (preserving style, values and formulas)
            for (int r = sourceArea.StartRow; r <= sourceArea.EndRow; r++)
            {
                for (int c = sourceArea.StartColumn; c <= sourceArea.EndColumn; c++)
                {
                    Cell srcCell = cells[r, c];
                    Cell destCell = cells[r + rowOffset, c + colOffset];

                    // Copy value
                    destCell.PutValue(srcCell.Value);

                    // Copy formula (if any)
                    if (!string.IsNullOrEmpty(srcCell.Formula))
                        destCell.Formula = srcCell.Formula;

                    // Copy style
                    destCell.SetStyle(srcCell.GetStyle());
                }
            }

            // Optionally clear the original range if you truly want to "move" instead of copy
            for (int row = sourceArea.StartRow; row <= sourceArea.EndRow; row++)
            {
                for (int col = sourceArea.StartColumn; col <= sourceArea.EndColumn; col++)
                {
                    cells[row, col].PutValue(string.Empty);
                }
            }

            // Save the resulting workbook
            string movedPath = "MovedRange.xlsx";
            try
            {
                workbook.Save(movedPath);
                Console.WriteLine($"Saved moved workbook to {Path.GetFullPath(movedPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save moved workbook: {ex.Message}");
            }

            Console.WriteLine("Range E5:G10 has been moved to J5:L10 preserving formulas.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
