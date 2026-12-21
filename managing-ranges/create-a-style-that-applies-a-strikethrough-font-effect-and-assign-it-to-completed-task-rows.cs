// Title: Apply a strikethrough font to rows with "Completed" status in Excel using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# apply strikethrough to entire row when cell value is Completed | C# code to add strikeout font to rows based on a status column using Aspose.Cells | How to format completed tasks with strikethrough in an Excel file via Aspose.Cells .NET | Apply conditional strikeout style to Excel rows using the Aspose.Cells library | Set Font.IsStrikeout for rows in a workbook with Aspose.Cells C# example
// Tags: conditional row strikeout using Aspose.Cells | C# Aspose.Cells Font.IsStrikeout example | Excel row formatting with StyleFlag FontStrike | create named style with strikeout in Aspose.Cells | apply style to rows based on status column Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel workbook, locates the "Status" column, creates a style with Font.IsStrikeout enabled, and uses a StyleFlag (FontStrike) to apply the strikeout style to every cell in rows where the status equals "Completed", then saves the updated file.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "Tasks.xlsx";
        string outputPath = "Tasks_Styled.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Find the column index of the header "Status" (case‑insensitive)
            int statusCol = -1;
            Row headerRow = cells.Rows[0];
            for (int col = 0; col < cells.MaxColumn; col++)
            {
                string header = cells[0, col].StringValue?.Trim();
                if (!string.IsNullOrEmpty(header) && header.Equals("Status", StringComparison.OrdinalIgnoreCase))
                {
                    statusCol = col;
                    break;
                }
            }

            if (statusCol == -1)
            {
                Console.WriteLine("Error: Could not find a column named \"Status\" in the first row.");
                return;
            }

            // Prepare the strikethrough style
            Style strikeStyle = workbook.CreateStyle();
            strikeStyle.Font.IsStrikeout = true;          // Enable strikethrough
            // Ensure the font formatting is applied when using a named style (optional but safe)
            strikeStyle.IsFontApplied = true;

            // StyleFlag to indicate that only the FontStrike property should be applied
            StyleFlag flag = new StyleFlag
            {
                FontStrike = true
            };

            // Iterate over data rows (starting from row 1)
            int totalRows = cells.MaxDataRow + 1; // MaxDataRow is zero‑based
            for (int row = 1; row < totalRows; row++)
            {
                Cell statusCell = cells[row, statusCol];
                string status = statusCell.StringValue?.Trim();

                if (!string.IsNullOrEmpty(status) && status.Equals("Completed", StringComparison.OrdinalIgnoreCase))
                {
                    // Apply the strikethrough style to every cell in this row
                    for (int col = 0; col < cells.MaxColumn; col++)
                    {
                        Cell currentCell = cells[row, col];
                        // Preserve existing cell value; only modify style
                        currentCell.SetStyle(strikeStyle, flag);
                    }
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Successfully saved styled workbook to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
