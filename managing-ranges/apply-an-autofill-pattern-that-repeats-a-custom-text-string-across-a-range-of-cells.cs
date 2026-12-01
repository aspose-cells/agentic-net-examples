// Title: Repeating a custom text string across a column with Aspose.Cells AutoFill in C#
// Common Searches: Aspose.Cells C# autofill same text into a range of cells | C# copy a single cell value to multiple rows using Aspose.Cells AutoFill | How to use Aspose.Cells CreateRange and AutoFill to fill a column with a constant string | Populate Excel column with repeated text using Aspose.Cells in .NET | AutoFill method example for repeating custom text in Aspose.Cells C#
// Tags: AutoFill with CreateRange in Aspose.Cells | repeat constant string across Excel column C# | copy source cell value to target range Aspose.Cells | fill column with same text using Aspose.Cells API | Aspose.Cells workbook save after AutoFill

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The example creates a new workbook, writes "Sample Text" into cell A1, defines A1 as the source range and A2:A20 as the target range, then uses the AutoFill method to copy the source value into each cell of the target range, and finally saves the workbook as AutofillCustomText.xlsx.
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

            // Define the custom text to repeat
            string customText = "Sample Text";

            // Put the custom text into the source cell (A1)
            cells["A1"].PutValue(customText);

            // Create the source range (single cell A1)
            AsposeRange sourceRange = cells.CreateRange("A1");

            // Define the target range where the text should be repeated (A2:A20)
            AsposeRange targetRange = cells.CreateRange("A2:A20");

            // Perform autofill – copies the value from the source to each cell in the target
            sourceRange.AutoFill(targetRange);

            // Save the workbook
            string outputPath = "AutofillCustomText.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Autofill completed. Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
