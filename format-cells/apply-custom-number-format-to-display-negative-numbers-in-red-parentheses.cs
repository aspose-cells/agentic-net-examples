// Title: How to format negative numbers in red parentheses with a custom number format using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# custom number format to show negative values in red parentheses | How to apply a red parentheses format for negative numbers in an Excel file using Aspose.Cells .NET | Set custom number format for a range of cells with Aspose.Cells API in C# | Display negative numbers in red with parentheses using Aspose.Cells workbook example
// Tags: custom number format red parentheses Aspose.Cells | apply style to cell range C# Aspose.Cells | negative number color formatting Excel .NET | set custom number format for workbook Aspose.Cells | Aspose.Cells number format string example

using System;
using Aspose.Cells;

namespace CustomNumberFormatDemo
{
    // The example creates a new workbook, defines a custom style with the format "#,##0_);[Red](#,##0)" to display negative numbers in red parentheses, applies this style to cells A1:A5, populates the range with positive and negative values, saves the workbook as CustomNumberFormatDemo.xlsx, and outputs confirmation messages to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Define a custom number format:
                // Positive numbers: normal
                // Negative numbers: red color and enclosed in parentheses
                // Example format string: "#,##0_);[Red](#,##0)"
                Style customStyle = workbook.CreateStyle();
                customStyle.Custom = "#,##0_);[Red](#,##0)";

                // Apply the style to a range of cells (A1:A5)
                // Using integer indices to avoid overload ambiguity
                Aspose.Cells.Range range = sheet.Cells.CreateRange(0, 0, 5, 1);
                range.ApplyStyle(customStyle, new StyleFlag { NumberFormat = true });

                // Populate the cells with sample data
                sheet.Cells["A1"].PutValue(1234);    // Positive
                sheet.Cells["A2"].PutValue(-5678);   // Negative
                sheet.Cells["A3"].PutValue(0);       // Zero
                sheet.Cells["A4"].PutValue(91011);   // Positive
                sheet.Cells["A5"].PutValue(-1213);   // Negative

                // Save the workbook
                string outputPath = "CustomNumberFormatDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Negative numbers are displayed in red parentheses according to the custom format.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
