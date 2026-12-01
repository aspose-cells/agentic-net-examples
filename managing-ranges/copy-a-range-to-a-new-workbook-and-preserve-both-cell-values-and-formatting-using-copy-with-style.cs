// Title: Copy a cell range with values, formulas, and formatting to a new workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy a specific range to another workbook while keeping cell styles | How to duplicate Excel range A1:C5 to a new .xlsx file preserving formatting with Aspose.Cells | C# example for copying range with formulas and comments to a new workbook using Aspose.Cells | Copy Excel cells to a new workbook preserving styles and drawings in .NET | Range.Copy method usage in Aspose.Cells to transfer data and formatting between workbooks
// Tags: aspose.cells range.copy preserving formatting | csharp copy range to new workbook | aspose.cells create matching destination range | aspose.cells save workbook as xlsx | aspose.cells copy formulas and comments

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range; // Alias to avoid conflict with System.Range

namespace CopyRangeWithStyleDemo
{
    // The sample loads source.xlsx, defines the A1:C5 range, creates a fresh workbook, builds a destination range of identical size, uses Range.Copy to transfer values, formulas, formatting, comments, and drawings, and saves the result as destination.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the source and destination workbooks.
            // Adjust these paths as needed for your environment.
            string sourcePath = "source.xlsx";
            string destinationPath = "destination.xlsx";

            // Verify that the source file exists.
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook.
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0]; // Use the first worksheet.

                // Define the range you want to copy.
                // Change the address to match the range you need.
                string rangeAddress = "A1:C5";
                AsposeRange sourceRange = sourceSheet.Cells.CreateRange(rangeAddress);

                // Create a new workbook for the destination.
                Workbook destWorkbook = new Workbook();
                // Remove the default empty sheet and add a fresh one.
                destWorkbook.Worksheets.Clear();
                Worksheet destSheet = destWorkbook.Worksheets.Add("CopiedData");

                // Create a destination range with the same size as the source range.
                int rowCount = sourceRange.RowCount;
                int colCount = sourceRange.ColumnCount;
                AsposeRange destRange = destSheet.Cells.CreateRange(0, 0, rowCount, colCount);

                // Copy the source range to the destination range.
                // This method copies values, formulas, formatting, comments, and drawing objects.
                sourceRange.Copy(destRange);

                // Save the destination workbook.
                destWorkbook.Save(destinationPath, SaveFormat.Xlsx);

                Console.WriteLine($"Range \"{rangeAddress}\" successfully copied from \"{sourcePath}\" to \"{destinationPath}\".");
                Console.WriteLine("Both cell values and formatting have been preserved.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the copy operation:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
