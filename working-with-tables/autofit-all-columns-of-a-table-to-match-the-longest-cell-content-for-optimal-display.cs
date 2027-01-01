using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If not supplied, defaults are used.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        Workbook workbook = null;

        try
        {
            // Load an existing workbook if the file exists; otherwise create a sample workbook.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                workbook = CreateSampleWorkbook();
            }

            // Work with the first worksheet (adjust if needed).
            Worksheet sheet = workbook.Worksheets[0];

            // Determine the used range to limit auto‑fit to actual data.
            int maxColumn = sheet.Cells.MaxColumn; // zero‑based index of the last column that contains data
            int maxRow = sheet.Cells.MaxRow;       // zero‑based index of the last row that contains data

            // Auto‑fit all columns that contain data.
            // Overload: AutoFitColumns(int firstColumn, int lastColumn)
            sheet.AutoFitColumns(0, maxColumn);
            Console.WriteLine($"Auto‑fitted columns 0 through {maxColumn} (total rows considered: {maxRow + 1}).");

            // Save the modified workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any errors; do not hide failures.
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
        finally
        {
            // Ensure resources are released.
            workbook?.Dispose();
        }
    }

    /// <summary>
    /// Creates a sample workbook containing a simple table with varying text lengths.
    /// This method is used when no input file is provided.
    /// </summary>
    /// <returns>A populated Workbook instance.</returns>
    static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];

        // Header row
        ws.Cells["A1"].PutValue("ID");
        ws.Cells["B1"].PutValue("Description");
        ws.Cells["C1"].PutValue("Quantity");
        ws.Cells["D1"].PutValue("Price");

        // Row 2 – short description
        ws.Cells["A2"].PutValue(1);
        ws.Cells["B2"].PutValue("Short");
        ws.Cells["C2"].PutValue(10);
        ws.Cells["D2"].PutValue(2.5);

        // Row 3 – long description (forces column B to expand)
        ws.Cells["A3"].PutValue(2);
        ws.Cells["B3"].PutValue("This is a considerably longer description that should cause the column to expand dramatically.");
        ws.Cells["C3"].PutValue(5);
        ws.Cells["D3"].PutValue(15.75);

        // Row 4 – medium description
        ws.Cells["A4"].PutValue(3);
        ws.Cells["B4"].PutValue("Medium length text");
        ws.Cells["C4"].PutValue(20);
        ws.Cells["D4"].PutValue(100.0);

        // Apply bold style to header row
        Style headerStyle = wb.CreateStyle();
        headerStyle.Font.IsBold = true;
        StyleFlag flag = new StyleFlag { FontBold = true };
        ws.Cells.CreateRange("A1:D1").ApplyStyle(headerStyle, flag);

        return wb;
    }
}