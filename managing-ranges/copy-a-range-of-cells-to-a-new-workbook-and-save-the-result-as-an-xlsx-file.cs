// Title: Copy a specific cell range from an existing workbook to a new workbook and save it as XLSX using Aspose.Cells for .NET (C#)
// Common Searches: how to copy cells A1:C5 to a new workbook with Aspose.Cells in C# | Aspose.Cells C# copy a range of cells and export to XLSX | C# example for copying a worksheet range to another workbook using Aspose.Cells | saving a copied cell range as an XLSX file with Aspose.Cells for .NET | Aspose.Cells Range.Copy method to create a new workbook in C#
// Tags: Aspose.Cells Range.Copy to new workbook | Aspose.Cells save workbook as Xlsx | C# copy cell range between workbooks | create empty workbook and paste range Aspose.Cells | copy A1:C5 range using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace CopyRangeToNewWorkbook
{
    // The sample program verifies the source XLSX file, creates a sample workbook with data in A1:C5 if needed, loads the source workbook, defines the A1:C5 range, creates a new empty workbook, copies the source range to the top‑left corner of the destination worksheet using the Range.Copy method, and saves the resulting workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string sourcePath = "SourceWorkbook.xlsx";
            string destinationPath = "CopiedRangeWorkbook.xlsx";

            try
            {
                // ------------------------------------------------------------
                // Step 1: Ensure the source workbook exists.
                // If it does not exist, create a sample workbook with data.
                // ------------------------------------------------------------
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Source file \"{sourcePath}\" not found. Creating a sample workbook...");

                    Workbook sampleSrc = new Workbook();
                    Worksheet sampleSheet = sampleSrc.Worksheets[0];
                    Cells srcCells = sampleSheet.Cells;

                    // Populate sample data in range A1:C5
                    for (int row = 0; row < 5; row++)
                    {
                        for (int col = 0; col < 3; col++)
                        {
                            srcCells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }

                    // Save the sample source workbook
                    sampleSrc.Save(sourcePath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample source workbook created at \"{sourcePath}\".");
                }

                // ------------------------------------------------------------
                // Step 2: Load the source workbook.
                // ------------------------------------------------------------
                Console.WriteLine($"Loading source workbook \"{sourcePath}\"...");
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceWorksheet = sourceWorkbook.Worksheets[0]; // using the first worksheet

                // ------------------------------------------------------------
                // Step 3: Define the range to copy.
                // Example: copy cells A1:C5 (adjust as needed).
                // ------------------------------------------------------------
                string rangeAddress = "A1:C5";
                Console.WriteLine($"Creating range \"{rangeAddress}\" from source worksheet...");
                Aspose.Cells.Range sourceRange = sourceWorksheet.Cells.CreateRange(rangeAddress);

                // ------------------------------------------------------------
                // Step 4: Create a new workbook that will receive the copied range.
                // ------------------------------------------------------------
                Console.WriteLine("Creating destination workbook...");
                Workbook destinationWorkbook = new Workbook(); // default empty workbook with one sheet
                Worksheet destinationWorksheet = destinationWorkbook.Worksheets[0];

                // ------------------------------------------------------------
                // Step 5: Copy the range to the destination worksheet.
                // ------------------------------------------------------------
                int destStartRow = 0;      // top‑left row in destination (0‑based)
                int destStartColumn = 0;   // top‑left column in destination (0‑based)

                Console.WriteLine($"Copying range to destination worksheet at row {destStartRow}, column {destStartColumn}...");

                try
                {
                    // Create a target range in the destination worksheet with the same size as the source range
                    Aspose.Cells.Range destRange = destinationWorksheet.Cells.CreateRange(
                        destStartRow,
                        destStartColumn,
                        sourceRange.RowCount,
                        sourceRange.ColumnCount);

                    // Perform the copy
                    sourceRange.Copy(destRange);
                }
                catch (Exception copyEx)
                {
                    Console.WriteLine("Error during range copy:");
                    Console.WriteLine(copyEx.Message);
                    throw;
                }

                // ------------------------------------------------------------
                // Step 6: Save the destination workbook as XLSX.
                // ------------------------------------------------------------
                Console.WriteLine($"Saving destination workbook to \"{destinationPath}\"...");
                destinationWorkbook.Save(destinationPath, SaveFormat.Xlsx);

                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                // Any exception is reported to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
