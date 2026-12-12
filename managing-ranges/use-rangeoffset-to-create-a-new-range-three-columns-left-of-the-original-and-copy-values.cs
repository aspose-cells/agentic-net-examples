// Title: Copy a range of cells three columns to the left using Range.GetOffset in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy cells from D1:D5 to A1:A5 using GetOffset | How to shift a range left by three columns with Aspose.Cells .NET API | Copy range values and formatting to an offset range in Aspose.Cells C# example | Using Range.GetOffset to create a destination range in an Aspose.Cells workbook | Aspose.Cells .NET move data from column D to column A programmatically
// Tags: Range.GetOffset copy values Aspose.Cells | offset range three columns left C# | copy range with formatting Aspose.Cells | create destination range A1:A5 Aspose.Cells | Aspose.Cells workbook range manipulation

using System;
using Aspose.Cells;

// The example creates a workbook, fills D1:D5 with sample values, defines a source Range for D1:D5, obtains a destination Range three columns to the left (A1:A5) using GetOffset(0, -3), copies the source values and formatting to the destination, and saves the file as RangeOffsetCopyDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate source data in column D (index 3) rows 1‑5
            for (int i = 0; i < 5; i++)
            {
                // Cells are zero‑based: row i, column 3 => D column
                sheet.Cells[i, 3].PutValue($"Value {i + 1}");
            }

            // Create a Range object that represents the source cells D1:D5
            Aspose.Cells.Range sourceRange = sheet.Cells.CreateRange("D1:D5");

            // Use GetOffset to create a new range three columns to the left (column A)
            Aspose.Cells.Range destinationRange = sourceRange.GetOffset(0, -3);

            // Copy the source range values (including formatting) to the destination range
            sourceRange.Copy(destinationRange);

            // Save the workbook to verify the result
            string outputPath = "RangeOffsetCopyDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine("Source range (D1:D5) values have been copied to the new range (A1:A5).");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
