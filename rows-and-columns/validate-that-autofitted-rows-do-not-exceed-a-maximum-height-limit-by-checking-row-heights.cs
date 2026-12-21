// Title: C# example: AutoFit rows then enforce a maximum row height in an Excel workbook using Aspose.Cells
// Common Searches: how to restrict Excel row height after AutoFitRow with Aspose.Cells in C# | C# Aspose.Cells validate row heights and cap them at a specific point value | auto‑fit rows and then limit row height to 30 points using Aspose.Cells .NET | programmatically reduce rows that exceed max height in an XLSX file with Aspose.Cells | check row height after AutoFitRow and set maximum in Aspose.Cells for .NET
// Tags: auto-fit rows Aspose.Cells C# | enforce maximum row height Aspose.Cells | row height inspection Aspose.Cells | Excel row height cap Aspose.Cells | adjust row height after AutoFitRow Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample loads or creates an XLSX workbook, auto‑fits each populated row, then iterates through the rows checking the Height property against a 30‑point limit. Rows exceeding the limit are logged and their height is reduced before saving the workbook.
class Program
{
    // Maximum allowed row height in points (default unit used by Aspose.Cells)
    const double MaxRowHeight = 30.0;

    static void Main(string[] args)
    {
        // Path to the source workbook. If the file does not exist we will create a sample workbook.
        string sourcePath = "input.xlsx";
        string resultPath = "output.xlsx";

        Workbook workbook = null;

        try
        {
            if (File.Exists(sourcePath))
            {
                // Load existing workbook
                workbook = new Workbook(sourcePath);
                Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
            }
            else
            {
                // Create a new workbook with sample data that will trigger row auto‑fit
                workbook = CreateSampleWorkbook();
                workbook.Save(sourcePath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created and saved to \"{sourcePath}\".");
            }

            // Work with the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Auto‑fit each row that contains data
            AutoFitAllRows(sheet);

            // Validate row heights against the maximum allowed height
            ValidateRowHeights(sheet);

            // Save the result
            workbook.Save(resultPath, SaveFormat.Xlsx);
            Console.WriteLine($"Processed workbook saved to \"{resultPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
        finally
        {
            workbook?.Dispose();
        }
    }

    private static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];

        // Row 0 – short text (should stay below the limit)
        ws.Cells["A1"].PutValue("Short");

        // Row 1 – long text that will cause the row to expand
        ws.Cells["A2"].PutValue("This is a very long piece of text that will be wrapped and cause the row height to increase dramatically when AutoFitRow is applied.");
        Style wrapStyle = ws.Cells["A2"].GetStyle();
        wrapStyle.IsTextWrapped = true;
        ws.Cells["A2"].SetStyle(wrapStyle);

        // Row 2 – another long text, but we will limit its height later
        ws.Cells["A3"].PutValue("Another extremely long string that should be wrapped across multiple lines to test the maximum row height enforcement logic.");
        ws.Cells["A3"].SetStyle(wrapStyle);

        // Row 3 – empty row (height should stay default)
        ws.Cells["A4"].PutValue(string.Empty);

        return wb;
    }

    /// <summary>
    /// Calls AutoFitRow for every row that contains data.
    /// </summary>
    private static void AutoFitAllRows(Worksheet sheet)
    {
        // Determine the last used row index
        int maxRow = sheet.Cells.MaxDataRow;

        // If the sheet is completely empty, there is nothing to autofit
        if (maxRow < 0)
        {
            Console.WriteLine("Worksheet contains no data; skipping AutoFitRow.");
            return;
        }

        for (int row = 0; row <= maxRow; row++)
        {
            try
            {
                sheet.AutoFitRow(row);
                Console.WriteLine($"AutoFitRow executed for row {row + 1}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to AutoFitRow for row {row + 1}: {ex.Message}");
            }
        }
    }

    /// <summary>
    /// Checks each row height and reports any rows that exceed MaxRowHeight.
    /// If a row exceeds the limit, its height is reduced to MaxRowHeight.
    /// </summary>
    private static void ValidateRowHeights(Worksheet sheet)
    {
        // Use the Rows collection to access individual Row objects
        RowCollection rows = sheet.Cells.Rows;

        // Determine the range we need to inspect – up to the last used row
        int lastRow = sheet.Cells.MaxDataRow;
        if (lastRow < 0)
        {
            Console.WriteLine("No rows to validate.");
            return;
        }

        for (int i = 0; i <= lastRow; i++)
        {
            double currentHeight = rows[i].Height; // Height is in points
            if (currentHeight > MaxRowHeight)
            {
                Console.WriteLine($"Row {i + 1} height {currentHeight:F2} exceeds maximum of {MaxRowHeight:F2}. Reducing to limit.");
                rows[i].Height = MaxRowHeight;
            }
            else
            {
                Console.WriteLine($"Row {i + 1} height {currentHeight:F2} is within the allowed limit.");
            }
        }
    }
}
