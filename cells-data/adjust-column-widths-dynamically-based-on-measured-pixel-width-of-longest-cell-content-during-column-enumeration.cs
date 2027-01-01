using System;
using System.IO;
using Aspose.Cells;

class ColumnWidthAdjuster
{
    static void Main()
    {
        try
        {
            // Load an existing workbook if it exists; otherwise create a new one.
            Workbook workbook;
            const string inputPath = "input.xlsx";
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook();
            }

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];

            // Example data – remove or replace when loading an existing workbook.
            sheet.Cells["A1"].PutValue("Short");
            sheet.Cells["A2"].PutValue("A much longer piece of text");
            sheet.Cells["B1"].PutValue("12345");
            sheet.Cells["B2"].PutValue("67890");
            sheet.Cells["C1"].PutValue("Lorem ipsum dolor sit amet, consectetur adipiscing elit.");

            // Determine the used range.
            int maxRow = sheet.Cells.MaxDataRow;
            int maxCol = sheet.Cells.MaxDataColumn;

            // Auto‑fit each column based on its content.
            for (int col = 0; col <= maxCol; col++)
            {
                sheet.AutoFitColumn(col);
            }

            // Save the workbook.
            const string outputPath = "AdjustedColumns.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}