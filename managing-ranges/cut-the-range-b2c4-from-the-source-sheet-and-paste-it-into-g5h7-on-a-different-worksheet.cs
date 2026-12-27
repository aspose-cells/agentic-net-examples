using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace CutAndPasteRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook with two worksheets
                Workbook workbook = new Workbook();

                // Get the first worksheet and rename it to "SourceSheet"
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "SourceSheet";

                // Insert a second worksheet named "DestinationSheet"
                Worksheet destSheet = workbook.Worksheets.Insert(1, SheetType.Worksheet, "DestinationSheet");

                // Populate the source range B2:C4 with sample data
                Cells sourceCells = sourceSheet.Cells;
                sourceCells["B2"].PutValue("Item1");
                sourceCells["C2"].PutValue(10);
                sourceCells["B3"].PutValue("Item2");
                sourceCells["C3"].PutValue(20);
                sourceCells["B4"].PutValue("Item3");
                sourceCells["C4"].PutValue(30);

                // Define the source range (B2:C4)
                AsposeRange sourceRange = sourceCells.CreateRange("B2:C4");

                // Define the destination range (G5:H7) on the destination worksheet
                Cells destCells = destSheet.Cells;
                AsposeRange destRange = destCells.CreateRange("G5:H7");

                // Copy the source range to the destination range (values, formulas, formatting, etc.)
                sourceRange.Copy(destRange);

                // Clear the original source range to emulate a "cut" operation
                sourceRange.Clear();

                // Save the workbook to a file
                string outputPath = "CutPasteResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Range B2:C4 was cut from '{sourceSheet.Name}' and pasted into G5:H7 of '{destSheet.Name}'.");
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred while cutting and pasting the range:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}