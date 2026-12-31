using System;
using System.IO;
using Aspose.Cells;

namespace CombineWorkbooksPreserveFormatting
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the source and destination workbooks.
            // Adjust these paths as needed for your environment.
            string sourcePath = "Source.xlsx";
            string destinationPath = "Destination.xlsx";
            string outputPath = "Combined.xlsx";

            // Verify that the input files exist.
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file not found at '{sourcePath}'.");
                return;
            }

            if (!File.Exists(destinationPath))
            {
                Console.WriteLine($"Error: Destination file not found at '{destinationPath}'.");
                return;
            }

            try
            {
                // Load the source and destination workbooks.
                Workbook sourceWb = new Workbook(sourcePath);
                Workbook destWb = new Workbook(destinationPath);

                // Work with the first worksheet of each workbook.
                Worksheet sourceWs = sourceWb.Worksheets[0];
                Worksheet destWs = destWb.Worksheets[0];

                // Determine the first empty row in the destination worksheet.
                int destStartRow = destWs.Cells.MaxDataRow + 1;

                // Get the used range of the source worksheet.
                int sourceMaxRow = sourceWs.Cells.MaxDataRow;
                int sourceMaxCol = sourceWs.Cells.MaxDataColumn;

                // Copy values only (no style) from source to destination.
                for (int srcRow = 0; srcRow <= sourceMaxRow; srcRow++)
                {
                    for (int srcCol = 0; srcCol <= sourceMaxCol; srcCol++)
                    {
                        Cell srcCell = sourceWs.Cells[srcRow, srcCol];

                        // Skip cells that have no value and no formula to avoid overwriting formatting.
                        if (srcCell.Value == null && string.IsNullOrEmpty(srcCell.Formula))
                            continue;

                        // Retrieve the raw value (not the formatted string).
                        object value = srcCell.Value;

                        // Destination cell coordinates.
                        int destRow = destStartRow + srcRow;
                        int destCol = srcCol;

                        Cell destCell = destWs.Cells[destRow, destCol];

                        // Preserve any existing style on the destination cell by NOT modifying it.
                        // Only set the value.
                        destCell.PutValue(value);
                    }
                }

                // Preserve merged cells from the source worksheet.
                // Use the recommended GetMergedAreas() method.
                foreach (CellArea mergedArea in sourceWs.Cells.GetMergedAreas())
                {
                    // Translate the merged area to the destination coordinates.
                    CellArea destArea = mergedArea;
                    destArea.StartRow += destStartRow;
                    destArea.EndRow += destStartRow;

                    // Apply the merged region in the destination worksheet.
                    destWs.Cells.Merge(
                        destArea.StartRow,
                        destArea.StartColumn,
                        destArea.EndRow - destArea.StartRow + 1,
                        destArea.EndColumn - destArea.StartColumn + 1);
                }

                // Save the combined workbook.
                destWb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Successfully combined workbooks. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the combine operation:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}