// Title: How to fill cells with the workbook’s Accent4 theme color for dates occurring in the current month using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# highlight cells that contain dates in the current month with theme Accent4 color | apply workbook theme color as background to date cells in .NET Excel using Aspose.Cells | C# code to set solid fill from Accent4 theme for cells with DateTime values this month | retrieve Accent4 theme color and style date cells in an Excel workbook with Aspose.Cells | conditional formatting based on current month dates using Aspose.Cells .NET
// Tags: apply accent4 theme color fill Aspose.Cells | highlight current month date cells C# | create solid background style Aspose.Cells | retrieve workbook theme color .NET | iterate cells date validation Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ApplyAccent4ToCurrentMonthDates
{
    // The example loads an Excel workbook, gets the Accent4 color from the workbook’s theme, scans every worksheet for cells containing DateTime values that fall within the current month, creates a style with a solid fill using the retrieved Accent4 color, applies the style to those cells, and saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If not provided, default to "input.xlsx" and "output.xlsx" in the executable's directory.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Retrieve the Accent4 color from the workbook's theme using GetThemeColor.
                Color accent4Color = workbook.GetThemeColor(ThemeColorType.Accent4);

                // Get the current month and year for comparison.
                DateTime now = DateTime.Now;
                int currentYear = now.Year;
                int currentMonth = now.Month;

                // Process each worksheet in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Determine the used range to limit iteration.
                    int maxRow = sheet.Cells.MaxDataRow;
                    int maxColumn = sheet.Cells.MaxDataColumn;

                    // Iterate through all cells that contain data.
                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxColumn; col++)
                        {
                            Cell cell = sheet.Cells[row, col];

                            // Check if the cell holds a DateTime value.
                            if (cell.Type == CellValueType.IsDateTime)
                            {
                                DateTime cellDate = cell.DateTimeValue;

                                // Verify the date falls within the current month and year.
                                if (cellDate.Year == currentYear && cellDate.Month == currentMonth)
                                {
                                    // Create a new style based on the workbook's style pool.
                                    Style dateStyle = workbook.CreateStyle();

                                    // Apply the Accent4 color as a solid fill.
                                    dateStyle.ForegroundColor = accent4Color;
                                    dateStyle.Pattern = BackgroundType.Solid;

                                    // Assign the style to the cell.
                                    cell.SetStyle(dateStyle);
                                }
                            }
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook processed successfully. Saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
