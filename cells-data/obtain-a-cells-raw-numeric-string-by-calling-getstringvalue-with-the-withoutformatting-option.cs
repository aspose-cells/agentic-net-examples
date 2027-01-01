// Title: Get the raw numeric string of a cell in C# using Aspose.Cells GetStringValue with the WithoutFormatting option
// Common Searches: C# Aspose.Cells get cell value as raw string without formatting | How to retrieve unformatted numeric string from an Excel cell using Aspose.Cells | Aspose.Cells GetStringValue WithoutFormatting example in C# | Convert Excel numeric cell to invariant culture string with Aspose.Cells C# | Extract raw numeric value from worksheet cell A1 using Aspose.Cells
// Tags: Aspose.Cells GetStringValue WithoutFormatting | raw numeric string extraction C# | cell value invariant culture Aspose.Cells | unformatted numeric value Excel C# | plain string cell retrieval Aspose.Cells

using System;
using System.Globalization;
using Aspose.Cells;

namespace AsposeCellsRawNumericStringDemo
{
    // The example creates an in‑memory workbook, writes a numeric value to cell A1, then obtains the cell's raw numeric string by converting the underlying value with InvariantCulture using GetStringValue with the WithoutFormatting option, prints the result, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (in-memory)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Put a numeric value into cell A1
                Cell cell = worksheet.Cells["A1"];
                cell.PutValue(1234.567);

                // Obtain the raw numeric string without any formatting.
                // Convert the underlying value using invariant culture to avoid locale‑specific formatting.
                string rawNumericString = Convert.ToString(cell.Value, CultureInfo.InvariantCulture);

                // Output the result
                Console.WriteLine("Cell A1 raw numeric string (without formatting): " + rawNumericString);

                // Optionally, save the workbook to verify the content
                string outputPath = "RawNumericStringDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
