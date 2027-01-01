using System;
using System.IO;
using Aspose.Cells;

namespace CopyRangeAndFreezeTopRow
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define source and destination file paths
            string sourcePath = "source.xlsx";
            string destinationPath = "destination.xlsx";

            // Verify that the source file exists
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0]; // use the first worksheet

                // Define the range to copy (adjust as needed)
                // Example: copy cells A1:C10
                string sourceRangeAddress = "A1:C10";
                Aspose.Cells.Range sourceRange = sourceSheet.Cells.CreateRange(sourceRangeAddress);

                // Create a new workbook for the destination
                Workbook destWorkbook = new Workbook(); // creates an empty workbook with one default sheet
                Worksheet destSheet = destWorkbook.Worksheets[0];

                // Create a destination range with the same size as the source range
                int startRow = sourceRange.FirstRow;
                int startColumn = sourceRange.FirstColumn;
                int rowCount = sourceRange.RowCount;
                int columnCount = sourceRange.ColumnCount;
                Aspose.Cells.Range destRange = destSheet.Cells.CreateRange(startRow, startColumn, rowCount, columnCount);

                // Copy the source range into the destination range
                sourceRange.Copy(destRange);

                // Freeze the top row in the destination worksheet view
                // Freezing at cell A2 with 1 frozen row and 0 frozen columns will lock the first row.
                destSheet.FreezePanes("A2", 1, 0);

                // Save the destination workbook
                destWorkbook.Save(destinationPath, SaveFormat.Xlsx);

                Console.WriteLine($"Range \"{sourceRangeAddress}\" copied successfully to \"{destinationPath}\".");
                Console.WriteLine("Top row has been frozen in the destination worksheet.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}