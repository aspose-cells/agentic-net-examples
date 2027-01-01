using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Create a style with a custom currency number format
            Style currencyStyle = workbook.CreateStyle();
            currencyStyle.Custom = "$#,##0.00";

            // Define which parts of the style should be applied (only the number format)
            StyleFlag flag = new StyleFlag();
            flag.NumberFormat = true;   // Apply only the number format

            // Apply the style to the range R2:R20
            Aspose.Cells.Range range = worksheet.Cells.CreateRange("R2", "R20");
            range.ApplyStyle(currencyStyle, flag);

            // (Optional) Populate the range with sample numeric values to see the formatting
            for (int row = 2; row <= 20; row++)
            {
                // Column R is the 18th column (zero‑based index 17)
                worksheet.Cells[row - 1, 17].PutValue(row * 10);
            }

            // Save the workbook
            string outputPath = "CurrencyStyle.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'. Currency format applied to R2:R20.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}