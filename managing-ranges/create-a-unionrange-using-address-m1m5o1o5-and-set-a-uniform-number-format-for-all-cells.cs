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

            // Create a UnionRange that consists of columns M1:M5 and O1:O5 on the first sheet (index 0)
            UnionRange unionRange = workbook.Worksheets.CreateUnionRange("M1:M5,O1:O5", 0);

            // (Optional) Populate the cells with sample numeric data so the number format can be observed
            // Column M
            for (int row = 0; row < 5; row++)
            {
                worksheet.Cells[row, 12].PutValue(row + 1); // Column M is index 12 (0‑based)
            }
            // Column O
            for (int row = 0; row < 5; row++)
            {
                worksheet.Cells[row, 14].PutValue((row + 1) * 10); // Column O is index 14
            }

            // Create a style with a uniform number format (e.g., two decimal places)
            Style numberStyle = workbook.CreateStyle();
            numberStyle.Custom = "0.00"; // Custom number format string

            // Define which style attributes to apply – only the number format in this case
            StyleFlag flag = new StyleFlag { NumberFormat = true };

            // Apply the style to the entire union range
            unionRange.ApplyStyle(numberStyle, flag);

            // Save the workbook
            string outputPath = "UnionRangeNumberFormat.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}