// Title: Copy a cell range to a new workbook and protect the workbook with a password using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy range A1:C5 to a new Excel file | How to apply password protection to an entire workbook after copying cells with Aspose.Cells | C# example for creating a new workbook, copying a range, and setting a workbook password | Programmatically protect an Aspose.Cells workbook with a password in .NET | Copy cells to a new workbook and save it as a password‑protected XLSX using Aspose.Cells
// Tags: Range.Copy to another workbook Aspose.Cells C# | Workbook.Protect password protection Aspose.Cells | initialize empty workbook and transfer cells Aspose.Cells | save workbook as password‑protected XLSX Aspose.Cells | define source and destination ranges Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace CopyRangeAndProtectWorkbook
{
    // The sample program ensures a source.xlsx file exists (creating one if needed), loads it, defines the range A1:C5, creates an empty workbook, transfers the source range into the top‑left corner of the new worksheet, protects the entire destination workbook with the password "MySecret123" using ProtectionType.All, and saves the result as destination_protected.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            const string sourcePath = "source.xlsx";
            const string destinationPath = "destination_protected.xlsx";
            const string password = "MySecret123";

            try
            {
                // ------------------------------------------------------------
                // 1. Ensure a source workbook exists.
                // ------------------------------------------------------------
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Source file \"{sourcePath}\" not found. Creating a sample workbook.");

                    Workbook sample = new Workbook();
                    Worksheet sheet = sample.Worksheets[0];
                    Cells cells = sheet.Cells;

                    for (int row = 0; row < 5; row++)
                    {
                        for (int col = 0; col < 3; col++)
                        {
                            cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }

                    sample.Save(sourcePath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample source workbook created at \"{sourcePath}\".");
                }

                // ------------------------------------------------------------
                // 2. Load the source workbook and define the range to copy.
                // ------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceWorksheet = sourceWorkbook.Worksheets[0];
                const string rangeAddress = "A1:C5";
                Aspose.Cells.Range sourceRange = sourceWorksheet.Cells.CreateRange(rangeAddress);

                // ------------------------------------------------------------
                // 3. Create a new workbook and copy the range into it.
                // ------------------------------------------------------------
                Workbook destinationWorkbook = new Workbook(); // empty workbook
                Worksheet destinationWorksheet = destinationWorkbook.Worksheets[0];

                // Create a destination range at the top‑left corner with the same size as the source range
                Aspose.Cells.Range destRange = destinationWorksheet.Cells.CreateRange(
                    0, 0, sourceRange.RowCount, sourceRange.ColumnCount);

                // Copy the source range into the destination range
                sourceRange.Copy(destRange);

                // ------------------------------------------------------------
                // 4. Protect the entire workbook with a password.
                // ------------------------------------------------------------
                destinationWorkbook.Protect(ProtectionType.All, password);

                // ------------------------------------------------------------
                // 5. Save the protected workbook.
                // ------------------------------------------------------------
                destinationWorkbook.Save(destinationPath, SaveFormat.Xlsx);
                Console.WriteLine($"Range \"{rangeAddress}\" copied and workbook saved as \"{destinationPath}\" with password protection.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
