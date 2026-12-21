// Title: Apply German locale currency formatting to Excel cells with Aspose.Cells for .NET without altering thread culture
// Common Searches: Aspose.Cells set workbook culture to de-DE for currency formatting in C# | How to format Excel cells as Euro using German culture in Aspose.Cells | Apply culture-specific number format to cells without changing Thread.CurrentThread.CurrentCulture | C# Aspose.Cells custom style "#,##0.00 €" respecting workbook culture | Save Excel file with German currency format using Aspose.Cells .NET
// Tags: Aspose.Cells workbook cultureinfo de-de | German euro custom number format Aspose.Cells | apply culture-aware style to Excel cells C# | cell style currency format independent of thread culture | save workbook with locale-specific formatting xlsx

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

// The example loads (or creates) an Excel workbook, assigns the workbook's Settings.CultureInfo to German (de-DE) without modifying the thread culture, defines a custom style using the Euro format "#,##0.00 €" that inherits the workbook's culture, applies this style to cells B2:B5 (adding sample values if empty), recalculates formulas, and saves the result as a new XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output workbooks
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Ensure a workbook exists – if not, create a simple one with numeric values
        if (!File.Exists(inputPath))
        {
            CreateSampleWorkbook(inputPath);
            Console.WriteLine($"Sample workbook created at '{inputPath}'.");
        }

        // Load the workbook
        Workbook workbook = new Workbook(inputPath);

        // Apply German culture to the workbook settings (no thread culture changes)
        workbook.Settings.CultureInfo = new CultureInfo("de-DE");
        Console.WriteLine($"Workbook culture set to: {workbook.Settings.CultureInfo.Name}");

        // Get the first worksheet
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Define the range that contains currency values (B2:B5 in this example)
        int startRow = 1; // zero‑based index (row 2)
        int endRow = 4;   // row 5
        int columnIndex = 1; // column B

        // Create a style with a custom currency format.
        // The format string uses generic placeholders; Aspose.Cells will adapt it to the workbook's culture.
        Style currencyStyle = workbook.CreateStyle();
        currencyStyle.Custom = "#,##0.00 €";          // generic format
        // Ensure the style respects the workbook's culture
        currencyStyle.CultureCustom = currencyStyle.Custom;

        // Apply the style to each target cell
        for (int row = startRow; row <= endRow; row++)
        {
            Cell cell = cells[row, columnIndex];
            // If the cell is empty, put a sample numeric value
            if (cell.Type == CellValueType.IsNull)
                cell.PutValue(1234.56 + row * 100); // just some varying numbers

            cell.SetStyle(currencyStyle);
        }

        // Recalculate formulas (if any) to reflect formatting changes
        workbook.CalculateFormula();

        // Save the modified workbook
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved with German currency formatting at '{outputPath}'.");

        // Display formatted values to verify culture‑specific output
        Console.WriteLine("\nFormatted currency values:");
        for (int row = startRow; row <= endRow; row++)
        {
            Cell cell = cells[row, columnIndex];
            Console.WriteLine($"Cell {cell.Name}: {cell.StringValue}");
        }
    }

    // Helper method to create a simple workbook with numeric data
    private static void CreateSampleWorkbook(string path)
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        Cells cells = ws.Cells;

        // Header
        cells["A1"].PutValue("Item");
        cells["B1"].PutValue("Price");

        // Sample data
        cells["A2"].PutValue("Apple");
        cells["B2"].PutValue(1.23);
        cells["A3"].PutValue("Banana");
        cells["B3"].PutValue(0.99);
        cells["A4"].PutValue("Cherry");
        cells["B4"].PutValue(2.5);
        cells["A5"].PutValue("Date");
        cells["B5"].PutValue(3.75);

        wb.Save(path, SaveFormat.Xlsx);
    }
}
