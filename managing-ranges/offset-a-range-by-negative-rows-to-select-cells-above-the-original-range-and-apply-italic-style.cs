// Title: How to offset a cell range upward with GetOffset and apply italic formatting using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# offset range upward by two rows | apply italic font to a shifted range in Aspose.Cells | using GetOffset(-2,0) to select cells above original range in .NET | style only italic on a range after offsetting in Aspose.Cells | example of creating and styling an offset range in a C# workbook
// Tags: GetOffset method with negative rows Aspose.Cells | italic font formatting via StyleFlag Aspose.Cells | offsetting a range upward in Excel using C# | range styling after offset Aspose.Cells | create shifted range and apply style Aspose.Cells

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The example creates a workbook, fills column A with sample data, defines the range A4:A6, offsets it upward by two rows using GetOffset(-2, 0) to target A2:A4, builds an italic font style, applies only the italic attribute to the offset range with a StyleFlag, and saves the file as OffsetItalicDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data in column A (rows 1 to 7)
            for (int i = 0; i < 7; i++)
            {
                worksheet.Cells[i, 0].PutValue($"Row {i + 1}");
            }

            // Define the original range (e.g., cells A4:A6)
            AsposeRange originalRange = worksheet.Cells.CreateRange("A4:A6");

            // Offset the range by -2 rows (select cells two rows above)
            // Use GetOffset to obtain the new range
            AsposeRange offsetRange = originalRange.GetOffset(-2, 0);

            // Create a style with italic font
            Style italicStyle = workbook.CreateStyle();
            italicStyle.Font.IsItalic = true;

            // Apply the italic style to the offset range
            StyleFlag flag = new StyleFlag
            {
                FontItalic = true // apply only italic formatting
            };
            offsetRange.ApplyStyle(italicStyle, flag);

            // Save the workbook
            string outputPath = "OffsetItalicDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine($"Original range: {originalRange.RefersTo}");
            Console.WriteLine($"Offset range (negative rows): {offsetRange.RefersTo}");
            Console.WriteLine("Italic style applied to the offset range.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
