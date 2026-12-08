// Title: Apply IFERROR in Aspose.Cells for .NET to return a default text when a division by zero occurs
// Common Searches: Aspose.Cells C# IFERROR formula to prevent #DIV/0! error | How to set a custom default value for division by zero using Aspose.Cells .NET | Calculate Excel formulas with IFERROR and save the workbook with Aspose.Cells | C# example of using IFERROR in Aspose.Cells to handle formula errors | Aspose.Cells workbook calculation with IFERROR and custom error message
// Tags: IFERROR formula Aspose.Cells .NET | division by zero handling Aspose.Cells | programmatic formula calculation Aspose.Cells | save workbook as Xlsx Aspose.Cells | custom error text Excel formula Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook, writes numerator and denominator values (including a zero denominator), assigns IFERROR formulas to cells C1 and C2 to display "Div/0" when division fails, forces formula calculation, prints the results, and saves the file as IFErrorExample.xlsx.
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

            // Populate cells with data (including a division‑by‑zero case)
            cells["A1"].PutValue(10);   // Numerator
            cells["B1"].PutValue(0);    // Denominator (zero)
            cells["A2"].PutValue(20);
            cells["B2"].PutValue(5);

            // Apply IFERROR formula: if division fails, show a default text
            cells["C1"].Formula = @"=IFERROR(A1/B1, ""Div/0"")";
            cells["C2"].Formula = @"=IFERROR(A2/B2, ""Div/0"")";

            // Force calculation of all formulas
            workbook.CalculateFormula();

            // Write the results to the console
            Console.WriteLine($"C1 ({cells["C1"].Name}) = {cells["C1"].StringValue}");
            Console.WriteLine($"C2 ({cells["C2"].Name}) = {cells["C2"].StringValue}");

            // Save the workbook to a file
            string outputPath = "IFErrorExample.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Log any unexpected errors
            Console.Error.WriteLine($"Exception encountered: {ex}");
        }
    }
}
