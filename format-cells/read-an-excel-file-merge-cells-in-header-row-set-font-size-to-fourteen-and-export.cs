// Title: Merge header cells A1:D1 and apply a 14‑point font style using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# merge cells A1:D1 and set font size to 14 | How to apply a 14 point font to a merged header row with Aspose.Cells for .NET | Create and use StyleFlag to style merged cells in an Excel workbook using Aspose.Cells C# | Saving a workbook after merging header cells with Aspose.Cells .NET example | Set header text and font size in merged cells using Aspose.Cells in C#
// Tags: header range merging Aspose.Cells | 14 point font styling Aspose.Cells | style merged cells Aspose.Cells | StyleFlag usage Aspose.Cells | export workbook to XLSX Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The C# program loads an existing XLSX file, merges cells A1:D1 in the first worksheet, creates a style with a 14‑point font using StyleFlag, applies the style to the merged range, writes a header value, and saves the modified workbook as a new XLSX file while handling missing files and runtime errors.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths.
        // Adjust these paths as needed for your environment.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException.
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Input file not found: '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook from the input file.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Merge cells in the header row.
            //    Example: merge cells A1 through D1 (row 0, columns 0-3).
            // ------------------------------------------------------------
            int headerRow = 0;          // Zero‑based index for the first row.
            int startColumn = 0;        // Column A.
            int totalRows = 1;          // Only one row.
            int totalColumns = 4;       // Merge A, B, C, D (4 columns).

            worksheet.Cells.Merge(headerRow, startColumn, totalRows, totalColumns);

            // ------------------------------------------------------------
            // 2. Set the font size of the merged header to 14 points.
            // ------------------------------------------------------------
            // Create a new style.
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.Size = 14;

            // Define a StyleFlag to apply only the font attribute.
            StyleFlag flag = new StyleFlag();
            flag.Font = true;

            // Apply the style to the merged range.
            // Using the range "A1:D1" for clarity.
            Aspose.Cells.Range headerRange = worksheet.Cells.CreateRange("A1:D1");
            headerRange.ApplyStyle(headerStyle, flag);

            // Optionally, set a value for the header to verify the merge.
            worksheet.Cells["A1"].PutValue("Merged Header");

            // ------------------------------------------------------------
            // 3. Save the modified workbook to the output file.
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Successfully processed '{inputPath}'.");
            Console.WriteLine($"Merged header cells, set font size to 14, and saved as '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing.
            Console.Error.WriteLine("An error occurred while processing the Excel file:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
