using System;
using System.IO;
using Aspose.Cells;

namespace MergeAndFreezeHeader
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = null;
            string outputPath = "MergedHeaderFrozen.xlsx";

            if (args.Length > 0)
            {
                inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: The specified input file does not exist: {inputPath}");
                    return;
                }
            }

            try
            {
                // Load existing workbook or create a new one
                Workbook workbook;
                if (inputPath != null)
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No input file provided. Creating a new workbook.");
                    workbook = new Workbook();
                }

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Merge cells across the top row (A1 to D1)
                // -------------------------------------------------
                // Merge 1 row starting at A1 (row 0, column 0) spanning 4 columns (A,B,C,D)
                int startRow = 0;
                int startColumn = 0;
                int totalRows = 1;
                int totalColumns = 4; // A, B, C, D

                Console.WriteLine("Merging cells A1:D1...");
                worksheet.Cells.Merge(startRow, startColumn, totalRows, totalColumns);

                // Set header text in the merged cell
                Cell headerCell = worksheet.Cells[startRow, startColumn];
                headerCell.PutValue("Merged Header - Visible When Scrolled");
                // Apply simple style to make the header stand out
                Style headerStyle = headerCell.GetStyle();
                headerStyle.HorizontalAlignment = TextAlignmentType.Center;
                headerStyle.VerticalAlignment = TextAlignmentType.Center;
                headerStyle.Font.IsBold = true;
                headerStyle.Font.Size = 14;
                headerCell.SetStyle(headerStyle);

                // Adjust row height for better appearance
                worksheet.Cells.SetRowHeight(startRow, 25);

                // -------------------------------------------------
                // 2. Freeze the merged header row
                // -------------------------------------------------
                // Freeze panes so that the first row stays visible.
                // Freeze at cell A2 (row index 1, column index 0) with 1 frozen row and 0 frozen columns.
                Console.WriteLine("Freezing the top row to keep the merged header visible...");
                worksheet.FreezePanes(1, 0, 1, 0);
                // Alternative using the string overload (uncomment if preferred):
                // worksheet.FreezePanes("A2", 1, 0);

                // -------------------------------------------------
                // 3. Save the workbook
                // -------------------------------------------------
                Console.WriteLine($"Saving the workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}