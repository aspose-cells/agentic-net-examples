using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths.
        // Adjust these paths as needed for your environment.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Verify that the input file exists before proceeding.
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0). Change the index if you need a different sheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // Step 1: Auto‑fit all columns.
            // This must be done before any freezing operation so that the
            // column widths are preserved when the view is changed.
            // ------------------------------------------------------------
            worksheet.AutoFitColumns();

            // ------------------------------------------------------------
            // Step 2: Freeze panes.
            // Freeze at cell C3 (row 3, column 3) with 3 rows and 3 columns
            // frozen. The overload FreezePanes(string cellName, int totalRows, int totalColumns)
            // is used here.
            // ------------------------------------------------------------
            worksheet.FreezePanes("C3", 3, 3);

            // ------------------------------------------------------------
            // Step 3: Save the modified workbook.
            // SaveFormat.Xlsx ensures the file is saved in the modern Excel format.
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Success: Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors without suppressing them.
            Console.WriteLine($"Exception: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}