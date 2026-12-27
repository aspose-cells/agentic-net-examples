using Aspose.Cells;
using System;
using System.Globalization;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Example textual representations of numbers
        string[] textualNumbers = { "123", "45.67", "1,234", "9.8e2", "-56" };

        // Populate cells with numeric values after conversion
        for (int i = 0; i < textualNumbers.Length; i++)
        {
            string text = textualNumbers[i];

            // Attempt to parse the string to a double using invariant culture
            if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out double numericValue))
            {
                // Store the numeric value; Aspose.Cells will treat it as a number
                sheet.Cells[i, 0].PutValue(numericValue);
            }
            else
            {
                // If parsing fails, store the original text
                sheet.Cells[i, 0].PutValue(text);
            }
        }

        // Save the workbook
        workbook.Save("NumericConversion.xlsx");
    }
}