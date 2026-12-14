// Title: Delete blank rows from the first worksheet of an Excel workbook using Aspose.Cells for .NET while preserving formulas (DeleteOptions.UpdateReference = true)
// Common Searches: Aspose.Cells C# delete empty rows and keep cell references updated | Remove blank rows from the first sheet in an Excel file with DeleteOptions.UpdateReference | How to iterate rows bottom‑up and delete blank rows using Aspose.Cells .NET | Preserve formulas when deleting rows in an Excel workbook with Aspose.Cells | DeleteRows method with UpdateReference true for empty rows in C#
// Tags: Aspose.Cells DeleteRows blank rows | DeleteOptions.UpdateReference example | C# remove empty rows Excel Aspose.Cells | preserve formulas after row deletion Aspose.Cells | bottom‑up row iteration Aspose.Cells

using System;
using Aspose.Cells;

// The sample loads an Excel workbook, accesses the first worksheet, scans all rows from the bottom up, and deletes any completely blank rows using Cells.DeleteRows with DeleteOptions.UpdateReference set to true, ensuring that formulas and cell references remain correct, then saves the updated file.
class Program
{
    static void Main()
    {
        // Paths to the input and output Excel files.
        // Ensure that input.xlsx exists in the same directory as the executable
        // or provide a full path to the file.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Load the workbook.
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // Get the first worksheet.
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Configure DeleteOptions to update references after a row is removed.
        DeleteOptions deleteOptions = new DeleteOptions
        {
            UpdateReference = true
        };

        // Determine the total number of rows to examine.
        // Using Cells.Rows.Count ensures we scan the entire sheet, not only the used range.
        int totalRows = cells.Rows.Count;

        // Iterate from the bottom up so that row indices remain valid after deletions.
        for (int rowIndex = totalRows - 1; rowIndex >= 0; rowIndex--)
        {
            // Row.IsBlank tells whether the row contains any data.
            if (cells.Rows[rowIndex].IsBlank)
            {
                // Delete the blank row with the configured DeleteOptions.
                // Deleting one row at a time keeps the logic simple.
                cells.DeleteRows(rowIndex, 1, deleteOptions);
            }
        }

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Blank rows removed successfully. Saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook \"{outputPath}\": {ex.Message}");
        }
    }
}
