// Title: Copy rows 5‑10 to rows 20‑25 in an Excel worksheet while preserving formatting with Aspose.Cells for .NET
// Common Searches: Aspose.Cells copy a range of rows preserving formatting C# | How to duplicate rows 5 to 10 to rows 20 to 25 using Aspose.Cells .NET | Copy rows with styles in Excel using Worksheet.Cells.CopyRows method | C# copy multiple rows in same worksheet preserving cell styles Aspose.Cells | Copy rows to new location in Excel file with Aspose.Cells API
// Tags: Worksheet.Cells.CopyRows with formatting | copy rows Excel .NET Aspose.Cells | preserve cell styles during row copy | zero‑based row indices Aspose.Cells | duplicate rows same worksheet C#

using System;
using System.IO;
using Aspose.Cells;

// The example loads (or creates) an Excel workbook, accesses the first worksheet, and uses Worksheet.Cells.CopyRows to copy rows 5‑10 (zero‑based indices 4‑9) to rows 20‑25 (indices 19‑24). The operation copies both data and formatting, then saves the result to a new file.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (adjust as needed)
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Load the workbook. If the input file does not exist, create a sample workbook.
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                workbook = CreateSampleWorkbook();
                workbook.Save(inputPath);
                Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
            }

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Rows are zero‑based in the API.
            // Source rows: 5‑10  => indices 4‑9
            // Destination rows: 20‑25 => indices 19‑24
            int sourceStartRow = 4;          // Row 5
            int destinationStartRow = 19;    // Row 20
            int rowCount = 6;                // Number of rows to copy (5,6,7,8,9,10)

            // Perform the copy. This overload copies both data and formatting.
            // The first argument is the source Cells collection.
            sheet.Cells.CopyRows(sheet.Cells, sourceStartRow, destinationStartRow, rowCount);
            Console.WriteLine($"Copied rows {sourceStartRow + 1}-{sourceStartRow + rowCount} to rows {destinationStartRow + 1}-{destinationStartRow + rowCount} preserving formatting.");

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }

    // Helper method to create a simple workbook with data in rows 5‑10 for demonstration.
    private static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];

        // Populate rows 5‑10 with sample data and some formatting
        for (int row = 4; row <= 9; row++) // rows 5‑10 (zero‑based)
        {
            ws.Cells[row, 0].PutValue($"Item {row - 3}");
            ws.Cells[row, 1].PutValue(row * 10);

            // Apply a simple style: bold font for the first column
            Style style = ws.Cells[row, 0].GetStyle();
            style.Font.IsBold = true;
            ws.Cells[row, 0].SetStyle(style);
        }

        return wb;
    }
}
