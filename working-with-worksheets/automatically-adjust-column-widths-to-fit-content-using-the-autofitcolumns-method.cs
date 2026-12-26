using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // 2. Populate the worksheet with sample data of varying lengths.
            // -----------------------------------------------------------------
            worksheet.Cells["A1"].PutValue("Short");
            worksheet.Cells["B1"].PutValue("This is a longer text that should cause column B to expand");
            worksheet.Cells["C1"].PutValue("Medium length");

            worksheet.Cells["A2"].PutValue("Another row with a very very long text that will need column A to be widened significantly");
            worksheet.Cells["B2"].PutValue(12345);
            worksheet.Cells["C2"].PutValue(DateTime.Now);

            // -----------------------------------------------------------------
            // 3. Display column widths before applying AutoFitColumns.
            // -----------------------------------------------------------------
            Console.WriteLine("Column widths BEFORE AutoFitColumns:");
            for (int col = 0; col < 3; col++)
            {
                double width = worksheet.Cells.GetColumnWidth(col);
                Console.WriteLine($"  Column {col} width: {width}");
            }

            // -----------------------------------------------------------------
            // 4. Auto‑fit all columns in the worksheet.
            // -----------------------------------------------------------------
            worksheet.AutoFitColumns();

            // -----------------------------------------------------------------
            // 5. Display column widths after the auto‑fit operation.
            // -----------------------------------------------------------------
            Console.WriteLine("Column widths AFTER AutoFitColumns:");
            for (int col = 0; col < 3; col++)
            {
                double width = worksheet.Cells.GetColumnWidth(col);
                Console.WriteLine($"  Column {col} width: {width}");
            }

            // -----------------------------------------------------------------
            // 6. Save the workbook to the current directory.
            // -----------------------------------------------------------------
            string outputFile = Path.Combine(Directory.GetCurrentDirectory(), "AutoFitColumnsResult.xlsx");
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to: {outputFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}