using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "Report";

            // -------------------------------------------------
            // 1. Create header row and apply background color
            // -------------------------------------------------
            string[] headers = { "ID", "Name", "Quantity", "Price", "Total" };
            for (int col = 0; col < headers.Length; col++)
            {
                worksheet.Cells[0, col].PutValue(headers[col]);
            }

            // Define a style with a solid fill background
            Style headerStyle = workbook.CreateStyle();
            headerStyle.ForegroundColor = Color.LightBlue;      // background color
            headerStyle.Pattern = BackgroundType.Solid;        // solid fill

            // Apply the style to the whole first row
            Row headerRow = worksheet.Cells.Rows[0];
            StyleFlag flag = new StyleFlag { All = true };
            headerRow.ApplyStyle(headerStyle, flag);

            // -------------------------------------------------
            // 2. Freeze the top row so the colored header stays visible
            // -------------------------------------------------
            // FreezePanes(row, column, freezedRows, freezedColumns)
            // Freeze the first row (row index 1) with 1 frozen row and 0 frozen columns
            worksheet.FreezePanes(1, 0, 1, 0);

            // -------------------------------------------------
            // (Optional) Add sample data below the header
            // -------------------------------------------------
            for (int i = 1; i <= 10; i++)
            {
                worksheet.Cells[i, 0].PutValue(i);                     // ID
                worksheet.Cells[i, 1].PutValue($"Item {i}");          // Name
                worksheet.Cells[i, 2].PutValue(i * 2);                // Quantity
                worksheet.Cells[i, 3].PutValue(5.5);                  // Price
                worksheet.Cells[i, 4].Formula = $"=C{i + 1}*D{i + 1}"; // Total = Quantity * Price
            }

            // Calculate formulas
            workbook.CalculateFormula();

            // Save the workbook
            string outputPath = "HeaderFreezeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}