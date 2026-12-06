// Title: How to apply a custom scientific notation format (three significant digits) to cells using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set scientific notation format with three significant digits | custom number format 0.00E+00 applied to a cell range in Aspose.Cells | use StyleFlag to change only number format in Aspose.Cells workbook | display large numbers in Excel as 1.23E+06 using Aspose.Cells .NET | format cell A1 as scientific notation with three sig digits in C#
// Tags: scientific notation custom format Aspose.Cells | three significant digits format .NET | StyleFlag number format Aspose.Cells | cell range custom number format C# | 0.00E+00 Excel format Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a workbook, writes a large numeric value to cell A1, defines a custom number format "0.00E+00" to show three significant digits in scientific notation, applies the format to the cell (or range) using a StyleFlag that targets only the number format, prints the original and formatted values, and saves the file as ScientificNotation_ThreeSigDigits.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Put a sample numeric value that will be displayed in scientific notation
            // Example value: 1234567.89
            cells["A1"].PutValue(1234567.89);

            // Create a style and set a custom number format for scientific notation
            // The format "0.00E+00" shows three significant digits (one before the decimal,
            // two after) e.g., 1.23E+06
            Style sciStyle = workbook.CreateStyle();
            sciStyle.Custom = "0.00E+00";

            // Apply only the number format part of the style using StyleFlag
            StyleFlag flag = new StyleFlag();
            flag.NumberFormat = true;

            // Apply the style to the target cell (or range)
            Aspose.Cells.Range range = cells.CreateRange("A1");
            range.ApplyStyle(sciStyle, flag);

            // Force calculation (not needed for plain values but good practice)
            workbook.CalculateFormula();

            // Display the formatted value in the console
            Console.WriteLine("Original value: " + cells["A1"].Value);
            Console.WriteLine("Formatted (scientific, 3 sig. digits): " + cells["A1"].StringValue);

            // Save the workbook to a file
            string outputPath = "ScientificNotation_ThreeSigDigits.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
