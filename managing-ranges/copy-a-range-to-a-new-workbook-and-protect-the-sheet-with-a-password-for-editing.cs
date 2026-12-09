// Title: Copy a cell range from one workbook to another and protect the destination sheet with a password using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy a range of cells to a new workbook example | How to protect an Aspose.Cells worksheet with a password after copying data | Manual copy of cell range between workbooks using Aspose.Cells .NET | Set full sheet protection with password in Aspose.Cells C# | Copy A1:C3 range to another workbook and apply sheet protection Aspose.Cells
// Tags: Aspose.Cells transfer cell block to another workbook | Aspose.Cells worksheet password protection C# | Aspose.Cells manual cell copy using loops | Aspose.Cells CellArea range creation | Aspose.Cells Protect method with ProtectionType.All

using System;
using System.IO;
using Aspose.Cells;

namespace CopyRangeAndProtectSheet
{
    // The example creates a source workbook, fills a 3×3 block of values, defines the A1:C3 CellArea, creates a destination workbook, manually copies each cell's value and style via nested loops, applies full sheet protection (ProtectionType.All) with a password, and saves both workbooks as XLSX files.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the output files (adjust as needed)
            const string sourceFilePath = "SourceWorkbook.xlsx";
            const string destinationFilePath = "DestinationWorkbook.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Create a source workbook and populate data.
                // -------------------------------------------------
                Workbook sourceWorkbook = new Workbook();
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
                sourceSheet.Name = "DataSheet";

                // Fill a 3x3 block with sample values.
                int value = 1;
                for (int row = 0; row < 3; row++)
                {
                    for (int col = 0; col < 3; col++)
                    {
                        sourceSheet.Cells[row, col].PutValue(value++);
                    }
                }

                // Save the source workbook (optional, just to visualize the original data).
                sourceWorkbook.Save(sourceFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Source workbook saved to '{sourceFilePath}'.");

                // -------------------------------------------------
                // 2. Define the range to copy (A1:C3).
                // -------------------------------------------------
                CellArea sourceRange = CellArea.CreateCellArea("A1", "C3");

                // -------------------------------------------------
                // 3. Create a destination workbook.
                // -------------------------------------------------
                Workbook destWorkbook = new Workbook();
                Worksheet destSheet = destWorkbook.Worksheets[0];
                destSheet.Name = "CopiedData";

                // -------------------------------------------------
                // 4. Copy the range from source to destination.
                // -------------------------------------------------
                // Manual copy because Cells.CopyRange is not available.
                for (int r = sourceRange.StartRow; r <= sourceRange.EndRow; r++)
                {
                    for (int c = sourceRange.StartColumn; c <= sourceRange.EndColumn; c++)
                    {
                        // Copy value
                        destSheet.Cells[r, c].PutValue(sourceSheet.Cells[r, c].Value);
                        // Copy style (optional)
                        destSheet.Cells[r, c].SetStyle(sourceSheet.Cells[r, c].GetStyle());
                    }
                }
                Console.WriteLine("Range copied to destination workbook.");

                // -------------------------------------------------
                // 5. Protect the destination worksheet with a password.
                // -------------------------------------------------
                const string sheetPassword = "EditOnly123";
                // Protect all possible actions (ProtectionType.All) and set the password.
                destSheet.Protect(ProtectionType.All, sheetPassword, null);
                Console.WriteLine($"Destination worksheet protected with password '{sheetPassword}'.");

                // -------------------------------------------------
                // 6. Save the destination workbook.
                // -------------------------------------------------
                destWorkbook.Save(destinationFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Destination workbook saved to '{destinationFilePath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
