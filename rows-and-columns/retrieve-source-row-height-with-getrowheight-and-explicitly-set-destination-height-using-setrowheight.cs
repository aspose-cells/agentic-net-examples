using System;
using System.IO;
using Aspose.Cells;

namespace RowHeightTransferDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for source and destination Excel files
            const string sourcePath = "source.xlsx";
            const string destinationPath = "destination.xlsx";

            // Row indices are zero‑based. Change as needed.
            const int sourceRowIndex = 1;      // second row in source sheet
            const int destinationRowIndex = 1; // second row in destination sheet

            try
            {
                // ------------------------------------------------------------
                // Verify that the source file exists
                // ------------------------------------------------------------
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Source file \"{sourcePath}\" not found.");
                    return;
                }

                // ------------------------------------------------------------
                // Load the source workbook and obtain its first worksheet
                // ------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceWorksheet = sourceWorkbook.Worksheets[0];

                // Retrieve the height of the specified source row.
                // Cells.GetRowHeight returns the height in points (double).
                double sourceRowHeight = sourceWorksheet.Cells.GetRowHeight(sourceRowIndex);
                Console.WriteLine($"Source row {sourceRowIndex + 1} height: {sourceRowHeight} points");

                // ------------------------------------------------------------
                // Create a new workbook for the destination and obtain its first worksheet
                // ------------------------------------------------------------
                Workbook destinationWorkbook = new Workbook(); // creates a new blank workbook
                Worksheet destWorksheet = destinationWorkbook.Worksheets[0];

                // Explicitly set the height of the destination row to match the source.
                // Cells.SetRowHeight expects height in points and validates the range (0‑409.5).
                destWorksheet.Cells.SetRowHeight(destinationRowIndex, sourceRowHeight);
                Console.WriteLine($"Destination row {destinationRowIndex + 1} height set to: {sourceRowHeight} points");

                // ------------------------------------------------------------
                // Save the destination workbook
                // ------------------------------------------------------------
                destinationWorkbook.Save(destinationPath, SaveFormat.Xlsx);
                Console.WriteLine($"Destination workbook saved to \"{destinationPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}