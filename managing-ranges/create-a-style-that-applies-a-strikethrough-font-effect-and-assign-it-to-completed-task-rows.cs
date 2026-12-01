// Title: How to add a strikethrough font style to completed task rows in an Excel file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply strikethrough formatting to rows where Status column equals Completed | C# code to strikeout entire row in Excel based on cell value using Aspose.Cells | Using StyleFlag FontStrike in Aspose.Cells to format completed tasks | Create and apply a gray strikethrough style to Excel rows with Aspose.Cells .NET | Conditional row styling in an Excel workbook with Aspose.Cells and C#
// Tags: Aspose.Cells style flag FontStrike | C# apply strikethrough style to Excel rows | conditional row formatting with Aspose.Cells | create strikeout font style Aspose.Cells | Excel task list completed status formatting .NET

using System;
using System.IO;
using Aspose.Cells;
using System.Drawing;

namespace AsposeCellsStrikethroughDemo
{
    // The example loads an existing workbook, finds the "Status" column, creates a gray strikeout font style, configures a StyleFlag with FontStrike enabled, and applies the style to every cell in rows whose status is "Completed", then saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "tasks.xlsx";
            string outputPath = "tasks_strikethrough.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Assume the first worksheet contains the task list
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the column index that holds the task status.
                // This demo assumes a header row in the first row (index 0) and looks for a column named "Status".
                int statusColumnIndex = -1;
                for (int col = 0; col < cells.MaxColumn; col++)
                {
                    string header = cells[0, col].StringValue?.Trim();
                    if (!string.IsNullOrEmpty(header) && header.Equals("Status", StringComparison.OrdinalIgnoreCase))
                    {
                        statusColumnIndex = col;
                        break;
                    }
                }

                if (statusColumnIndex == -1)
                {
                    Console.WriteLine("Error: Could not locate a \"Status\" column in the header row.");
                    return;
                }

                // Create a style with strikethrough font effect
                Style strikeStyle = workbook.CreateStyle();
                strikeStyle.Font.IsStrikeout = true;          // Enable strikethrough
                strikeStyle.Font.Color = Color.Gray;          // Optional visual tweak
                strikeStyle.Font.Size = 11;
                strikeStyle.IsFontApplied = true;            // Ensure font formatting is applied

                // Create a StyleFlag that tells the engine which parts of the style to apply.
                StyleFlag flag = new StyleFlag
                {
                    FontStrike = true,
                    FontColor = true,
                    FontSize = true,
                    // Other flags remain false to avoid overwriting unrelated formatting.
                };

                // Iterate over data rows (starting after header)
                for (int row = 1; row <= cells.MaxDataRow; row++)
                {
                    Cell statusCell = cells[row, statusColumnIndex];
                    if (statusCell == null) continue;

                    string status = statusCell.StringValue?.Trim();
                    if (string.Equals(status, "Completed", StringComparison.OrdinalIgnoreCase))
                    {
                        // Apply the strikethrough style to every cell in this row
                        for (int col = 0; col < cells.MaxColumn; col++)
                        {
                            Cell currentCell = cells[row, col];
                            if (currentCell == null) continue;

                            currentCell.SetStyle(strikeStyle, flag);
                        }
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Successfully saved the workbook with strikethrough styling to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
