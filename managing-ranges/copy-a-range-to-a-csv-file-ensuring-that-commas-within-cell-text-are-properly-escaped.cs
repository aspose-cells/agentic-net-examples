// Title: Export a specific Excel range to CSV with commas correctly quoted using Aspose.Cells for .NET
// Common Searches: how to export a defined cell range to a CSV file with Aspose.Cells C# | Aspose.Cells C# save selected range as CSV and handle commas in text | export A1:C5 from Excel to CSV with double‑quote escaping using Aspose.Cells | C# Aspose.Cells TxtSaveOptions ExportArea example for CSV output | save Excel subset to CSV ensuring commas are quoted in .NET
// Tags: range-to-CSV export Aspose.Cells | TxtSaveOptions comma separator quoting | ExportArea CellArea usage | CSV double‑quote escaping .NET | selected worksheet range export

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, defines a CellArea (e.g., A1:C5), configures TxtSaveOptions with a comma separator and normal quoting, sets ExportArea to the selected range, and saves it as a CSV file where any commas inside cell values are automatically enclosed in double quotes. It also creates a sample workbook if the source file is missing.
class Program
{
    static void Main()
    {
        // Paths for the source Excel file and the destination CSV file
        const string excelPath = "input.xlsx";
        const string csvPath = "output.csv";

        // Define the range to export (e.g., A1:C5)
        const string rangeAddress = "A1:C5";

        try
        {
            // Ensure the source workbook exists; if not, create a sample workbook
            if (!File.Exists(excelPath))
            {
                CreateSampleWorkbook(excelPath);
                Console.WriteLine($"Sample workbook created at '{excelPath}'.");
            }

            // Load the workbook
            Workbook workbook = new Workbook(excelPath);
            Worksheet worksheet = workbook.Worksheets[0]; // Use the first worksheet

            // Parse the range address into a CellArea
            string[] parts = rangeAddress.Split(':');
            CellArea exportArea = CellArea.CreateCellArea(parts[0], parts[1]);

            // Configure CSV save options
            TxtSaveOptions csvOptions = new TxtSaveOptions(SaveFormat.Csv)
            {
                Separator = ',',                 // Explicit comma separator
                SeparatorString = ",",
                QuoteType = TxtValueQuoteType.Normal,
                TrimLeadingBlankRowAndColumn = true,
                ExportArea = exportArea          // Export only the defined range
            };

            // Export the defined range to CSV using the configured options
            workbook.Save(csvPath, csvOptions);

            Console.WriteLine($"Range '{rangeAddress}' successfully exported to CSV file '{csvPath}'.");
            Console.WriteLine("Commas inside cell text are properly escaped with double quotes.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    /// <param name="filePath">The file path where the workbook will be saved.</param>
    private static void CreateSampleWorkbook(string filePath)
    {
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Header
            ws.Cells["A1"].PutValue("ID");
            ws.Cells["B1"].PutValue("Description");
            ws.Cells["C1"].PutValue("Amount");

            // Data rows (some descriptions contain commas)
            ws.Cells["A2"].PutValue(1);
            ws.Cells["B2"].PutValue("Apples, fresh and juicy");
            ws.Cells["C2"].PutValue(12.5);

            ws.Cells["A3"].PutValue(2);
            ws.Cells["B3"].PutValue("Bananas, ripe");
            ws.Cells["C3"].PutValue(8.75);

            ws.Cells["A4"].PutValue(3);
            ws.Cells["B4"].PutValue("Cherry pie, homemade");
            ws.Cells["C4"].PutValue(15.0);

            ws.Cells["A5"].PutValue(4);
            ws.Cells["B5"].PutValue("Dates (dry), sweet");
            ws.Cells["C5"].PutValue(20.0);

            // Save the workbook
            wb.Save(filePath);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Failed to create sample workbook: {ex.Message}");
        }
    }
}
