using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths.
        // Adjust these paths as needed for your environment.
        string inputPath = "input.xlsx";
        string outputPath = "output_unhidden.xlsx";

        // Verify that the input file exists before proceeding.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // -----------------------------------------------------------------
            // 1. Enable both vertical and horizontal scroll bars.
            // -----------------------------------------------------------------
            workbook.Settings.IsVScrollBarVisible = true;
            workbook.Settings.IsHScrollBarVisible = true;

            // -----------------------------------------------------------------
            // 2. Unhide all columns in every worksheet.
            // -----------------------------------------------------------------
            // WorkbookSettings.MaxColumn returns the maximum column index (zero‑based) supported by the format.
            int totalColumns = workbook.Settings.MaxColumn + 1;

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                for (int col = 0; col < totalColumns; col++)
                {
                    // Column.IsHidden is the correct property to control visibility.
                    sheet.Cells.Columns[col].IsHidden = false;
                }
            }

            // -----------------------------------------------------------------
            // 3. Save the modified workbook to the new location.
            // -----------------------------------------------------------------
            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any unexpected errors.
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}