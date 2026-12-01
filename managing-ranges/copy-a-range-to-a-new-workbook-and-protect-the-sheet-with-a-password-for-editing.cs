// Title: Copy a cell range to a new workbook and protect the worksheet with a password using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy range A1:C10 to a new Excel file and set worksheet protection password | How to protect a worksheet after copying a range with Aspose.Cells .NET | Create a new workbook from a specific range and lock the sheet with a password using Aspose.Cells | C# example for copying a cell range to another workbook and applying password protection | Aspose.Cells copy range to new workbook and enable sheet protection programmatically
// Tags: copy range to new workbook Aspose.Cells C# | worksheet password protection Aspose.Cells .NET | Aspose.Cells create workbook from range | protect sheet after range copy Aspose.Cells | range copy with styles and merged cells Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace CopyRangeAndProtectSheet
{
    // The sample loads a source Excel file, creates a specified cell range, copies the range (including values, styles, and merged cells) into a newly created workbook, applies password‑based protection to the destination worksheet, and saves the result as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - source Excel file path
            // 1 - destination Excel file path
            // 2 - range to copy (e.g., "A1:C10") [optional, default A1:C10]
            // 3 - password for protecting the destination sheet [optional, default "Password123"]
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: CopyRangeAndProtectSheet <sourceFile> <destFile> [range] [password]");
                return;
            }

            string sourcePath = args[0];
            string destPath = args[1];
            string rangeAddress = args.Length >= 3 ? args[2] : "A1:C10";
            string password = args.Length >= 4 ? args[3] : "Password123";

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook srcWorkbook = new Workbook(sourcePath);
                Worksheet srcSheet = srcWorkbook.Worksheets[0]; // Use the first worksheet

                // Create source range; if the address is invalid an exception will be thrown
                Aspose.Cells.Range srcRange;
                try
                {
                    srcRange = srcSheet.Cells.CreateRange(rangeAddress);
                }
                catch (Exception)
                {
                    Console.WriteLine($"Error: The range \"{rangeAddress}\" is not valid in the source worksheet.");
                    return;
                }

                // Create a new workbook for the destination
                Workbook destWorkbook = new Workbook();
                Worksheet destSheet = destWorkbook.Worksheets[0]; // First (and only) sheet

                // Create destination range with the same address
                Aspose.Cells.Range destRange = destSheet.Cells.CreateRange(rangeAddress);

                // Copy the range contents, styles, and merged cells
                srcRange.Copy(destRange);

                // Protect the destination worksheet with a password for editing
                destSheet.Protect(ProtectionType.All, password, null);

                // Save the destination workbook
                destWorkbook.Save(destPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully copied range \"{rangeAddress}\" from \"{sourcePath}\" to \"{destPath}\".");
                Console.WriteLine($"The destination sheet has been protected with password \"{password}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
