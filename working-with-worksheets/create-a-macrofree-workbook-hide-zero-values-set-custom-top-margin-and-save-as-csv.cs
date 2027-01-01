using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new, macro‑free workbook (default format is XLSX)
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0]; // get the first worksheet

            // 2. Populate some sample data (including zero values)
            worksheet.Cells["A1"].PutValue("Product");
            worksheet.Cells["B1"].PutValue("Quantity");
            worksheet.Cells["A2"].PutValue("Apple");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["A3"].PutValue("Banana");
            worksheet.Cells["B3"].PutValue(0); // zero value that we want to hide

            // 3. Hide zero values by applying a custom number format that does not display zeros
            // Format: positive;negative;zero;text  ->  "0;-0;;@"
            Style hideZeroStyle = workbook.CreateStyle();
            hideZeroStyle.Custom = "0;-0;;@";

            // Apply the style to the entire Quantity column (column B)
            // Use Cells.Columns to access the column collection
            worksheet.Cells.Columns[1].SetStyle(hideZeroStyle);

            // 4. Set a custom top margin (points: 1 point = 1/72 inch; 0.5 inch = 36 points)
            worksheet.PageSetup.TopMargin = 36;

            // 5. Save the workbook as CSV (macro‑free by definition)
            string outputPath = "output.csv";

            // Ensure the directory for the output file exists (if any)
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save with error handling
            try
            {
                workbook.Save(outputPath, SaveFormat.Csv);
                Console.WriteLine($"Workbook successfully saved as CSV to \"{outputPath}\".");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Error saving workbook: {saveEx.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}