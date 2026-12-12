// Title: How to apply a custom currency number format to a named range using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set custom number format for a named range in an Excel workbook | apply "$#,##0.00" currency format to cells defined by a named range with Aspose.Cells | use StyleFlag to modify only the number format of a named range in Aspose.Cells | retrieve the named range "CurrencyValues" and format its cells as currency in C# | Aspose.Cells example for applying a custom number format to a range obtained from Workbook.Names
// Tags: custom currency number format Aspose.Cells C# | apply style to named range Aspose.Cells | StyleFlag number format only Aspose.Cells | Workbook.Names retrieve range Aspose.Cells | range.ApplyStyle currency format C#

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel file, accesses the named range "CurrencyValues" via Workbook.Names, creates a style with the custom currency format "$#,##0.00", uses a StyleFlag to apply only the number format, applies the style to every cell in the range, and saves the modified workbook.
class Program
{
    static void Main()
    {
        // Paths to the input and output Excel files.
        string inputFile = "input.xlsx";
        string outputFile = "output.xlsx";

        try
        {
            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file '{inputFile}' was not found.");
                return;
            }

            // Load the workbook.
            Workbook workbook = new Workbook(inputFile);

            // Retrieve the named range "CurrencyValues".
            // Use the Names collection to get the Name object.
            Name namedRange = workbook.Worksheets.Names["CurrencyValues"];
            if (namedRange == null)
            {
                Console.WriteLine("Error: Named range 'CurrencyValues' was not found in the workbook.");
                return;
            }

            // Obtain the actual cell range that the name refers to.
            Aspose.Cells.Range range = namedRange.GetRange();

            // Create a new style and set a custom number format for currency.
            Style currencyStyle = workbook.CreateStyle();
            currencyStyle.Custom = "$#,##0.00";

            // Define a StyleFlag to indicate that only the number format should be applied.
            StyleFlag flag = new StyleFlag();
            flag.NumberFormat = true; // Apply only the number format part of the style.

            // Apply the style to every cell in the range.
            range.ApplyStyle(currencyStyle, flag);

            // Save the modified workbook.
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Custom number format applied to named range 'CurrencyValues' and saved as '{outputFile}'.");
        }
        catch (Exception ex)
        {
            // Catch any unexpected exceptions and display an error message.
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
