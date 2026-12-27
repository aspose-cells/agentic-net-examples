using System;
using Aspose.Cells;

namespace CustomNumberFormatDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data: positive, negative, and zero values
                sheet.Cells["A1"].PutValue(1234.56);   // Positive number
                sheet.Cells["A2"].PutValue(-1234.56); // Negative number
                sheet.Cells["A3"].PutValue(0);        // Zero

                // Create a custom style with a number format that shows negatives in red parentheses
                // Format sections: [positive];[negative];[zero]
                // Positive: "#,##0.00"
                // Negative: "[Red](#,##0.00)"  -> red color and parentheses
                // Zero: "0.00"
                Style customStyle = workbook.CreateStyle();
                customStyle.Custom = "#,##0.00;[Red](#,##0.00);0.00";

                // Apply only the number format part of the style
                StyleFlag flag = new StyleFlag();
                flag.NumberFormat = true;

                // Apply the style to the range A1:A3
                // Fully qualify the Range type to avoid conflict with System.Range
                Aspose.Cells.Range range = sheet.Cells.CreateRange(0, 0, 3, 1);
                range.ApplyStyle(customStyle, flag);

                // Save the workbook
                string outputPath = "CustomNumberFormat.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Check cells A1:A3 to see the custom number format applied.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}