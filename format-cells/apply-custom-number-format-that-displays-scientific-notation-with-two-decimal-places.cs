// Title: How to apply a custom scientific notation (0.00E+00) number format with two decimal places to a cell using Aspose.Cells for .NET
// Common Searches: c# aspose.cells set custom number format to scientific notation with two decimal places | aspose.cells use StyleFlag to apply only number format to a cell | apply 0.00E+00 format to a range in Aspose.Cells .NET | display numeric value in scientific notation using Aspose.Cells C# | format Excel cell as scientific notation with two decimal places in Aspose.Cells
// Tags: custom scientific notation format Aspose.Cells | apply number format to cell Aspose.Cells | 0.00E+00 format Aspose.Cells | StyleFlag number format application | range.ApplyStyle usage Aspose.Cells

using System;
using Aspose.Cells;

namespace ApplyScientificNumberFormat
{
    // The example creates a workbook, inserts a numeric value into cell A1, defines a style with the custom format "0.00E+00" to show numbers in scientific notation with two decimal places, uses a StyleFlag to restrict the change to the number format, applies the style to the cell via a range, prints the formatted string, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Put a numeric value into cell A1
                cells["A1"].PutValue(123456.789);

                // Create a style with a custom scientific notation format (two decimal places)
                Style sciStyle = workbook.CreateStyle();
                // The format string "0.00E+00" displays numbers in scientific notation with two decimal places
                sciStyle.Custom = "0.00E+00";

                // Use StyleFlag to apply only the number format part of the style
                StyleFlag flag = new StyleFlag();
                flag.NumberFormat = true;

                // Apply the style to the target cell (or range)
                Aspose.Cells.Range range = cells.CreateRange("A1");
                range.ApplyStyle(sciStyle, flag);

                // Optional: display the formatted string in console
                Console.WriteLine("Formatted value in A1: " + cells["A1"].StringValue);

                // Save the workbook to a file
                string outputPath = "ScientificNumberFormat_Output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
