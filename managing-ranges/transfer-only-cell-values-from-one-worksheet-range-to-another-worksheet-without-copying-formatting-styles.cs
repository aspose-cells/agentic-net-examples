// Title: Copy only cell values from a source range to another worksheet with Aspose.Cells for .NET (C#)
// Common Searches: how to copy only the values of a range to another sheet using Aspose.Cells C# | Aspose.Cells CopyValue example for transferring data without formatting | C# code to copy range values to a new worksheet while preserving original formatting | create matching destination range and clear contents before copying values in Aspose.Cells | transfer A1:C5 values to a different worksheet using Aspose.Cells .NET API | copy cell values without styles between worksheets Aspose.Cells
// Tags: CopyValue method range values Aspose.Cells | transfer range values without formatting .NET | create matching destination range Aspose.Cells | clear destination range contents Aspose.Cells | add worksheet for values‑only Aspose.Cells | copy cell values between worksheets C#

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The example loads a workbook, defines a source range (A1:C5) on the first worksheet, ensures a destination worksheet named "ValuesOnly" exists, creates a same‑size destination range starting at A1, clears any existing content, copies only the cell values (no formatting) using the CopyValue method, and saves the result as output.xlsx.
class Program
{
    static void Main()
    {
        const string sourcePath = "source.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the source file exists before proceeding
        if (!File.Exists(sourcePath))
        {
            Console.WriteLine($"Error: Source file \"{sourcePath}\" not found.");
            return;
        }

        try
        {
            // Load the source workbook
            Workbook workbook = new Workbook(sourcePath);

            // Get the first worksheet (source)
            Worksheet srcSheet = workbook.Worksheets[0];

            // Define the source range address
            const string srcRangeAddress = "A1:C5";

            // Create the source range object
            AsposeRange srcRange = srcSheet.Cells.CreateRange(srcRangeAddress);

            // Ensure the destination worksheet exists; create it if necessary
            const string destSheetName = "ValuesOnly";
            Worksheet destSheet = workbook.Worksheets[destSheetName] ??
                                 workbook.Worksheets.Add(destSheetName);

            // Create a destination range with the same size as the source range
            int destFirstRow = 0;
            int destFirstColumn = 0;
            int rowCount = srcRange.RowCount;
            int columnCount = srcRange.ColumnCount;
            AsposeRange destRange = destSheet.Cells.CreateRange(destFirstRow, destFirstColumn, rowCount, columnCount);

            // Optional: clear any existing content in the destination range
            destRange.ClearContents();

            // Copy only the cell values (no formatting) from source to destination
            srcRange.CopyValue(destRange);

            // Save the workbook with the transferred values
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Values transferred successfully from \"{srcRangeAddress}\" of sheet \"{srcSheet.Name}\" to sheet \"{destSheet.Name}\".");
            Console.WriteLine($"Result saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}
