using Aspose.Cells;
using System;
using System.Collections.Generic;
using System.IO;

class MyData
{
    // Date property to be formatted
    public DateTime MyDate { get; set; }

    // Made nullable to satisfy non‑nullable warning
    public string? Name { get; set; }
}

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Sample data with DateTime values
            List<MyData> data = new List<MyData>
            {
                new MyData { MyDate = new DateTime(2023, 1, 15), Name = "Alice" },
                new MyData { MyDate = new DateTime(2023, 2, 20), Name = "Bob" },
                new MyData { MyDate = new DateTime(2023, 3, 5),  Name = "Charlie" }
            };

            // Import the custom objects into the worksheet starting at cell A1 (row 0, column 0)
            // Use ImportTableOptions to indicate that the first row contains property names as headers
            ImportTableOptions importOptions = new ImportTableOptions
            {
                IsFieldNameShown = true
            };
            sheet.Cells.ImportCustomObjects(data.ToArray(), 0, 0, importOptions);

            // Create a style with the desired custom number format for dates
            Style dateStyle = workbook.CreateStyle();
            dateStyle.Custom = "dd-MMM-yyyy";

            // Define a style flag to apply only the number format
            StyleFlag flag = new StyleFlag
            {
                NumberFormat = true
            };

            // Apply the style to the date column (column A, rows 2 to data.Count+1)
            // Row index 1 because row 0 contains the header
            Aspose.Cells.Range dateRange = sheet.Cells.CreateRange(1, 0, data.Count, 1);
            dateRange.ApplyStyle(dateStyle, flag);

            // Define output file path
            string outputPath = "Output.xlsx";

            // Save the workbook to a file
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}