// Title: Copy a specific cell range to a new workbook and save as XLSX using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy A1:C3 range to a new workbook and export as XLSX | How to duplicate a range of cells into a separate Excel file with Aspose.Cells .NET | C# code to copy a worksheet range to another workbook and save as .xlsx using Aspose.Cells | Create a new workbook from a selected range in an existing Excel file with Aspose.Cells | Copy Excel range to new file programmatically in .NET
// Tags: Aspose.Cells range.Copy method | copy range to new workbook C# | export selected Excel range as XLSX Aspose.Cells | create destination workbook programmatically Aspose.Cells | C# copy cells between workbooks Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range; // Alias to avoid conflict with System.Range

namespace CopyRangeToNewWorkbook
{
    // The example loads a source workbook, defines a cell range (e.g., A1:C3), creates an empty destination workbook, creates a matching target range, copies the source range into the target using the Range.Copy method, and saves the new workbook as an XLSX file, with error handling for missing files or runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the source and destination files.
            string sourcePath = "source.xlsx";
            string destinationPath = "copied_range.xlsx";

            try
            {
                // Verify that the source file exists.
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Source file not found: {sourcePath}");
                    return;
                }

                // Load the source workbook.
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0]; // First worksheet

                // Define the range to copy (e.g., A1:C3).
                string rangeAddress = "A1:C3";
                AsposeRange sourceRange = sourceSheet.Cells.CreateRange(rangeAddress);

                // Create a new workbook that will receive the copied range.
                Workbook destWorkbook = new Workbook(); // Empty workbook with one default sheet
                Worksheet destSheet = destWorkbook.Worksheets[0]; // Destination worksheet

                // Create a target range in the destination sheet starting at cell A1.
                AsposeRange targetRange = destSheet.Cells.CreateRange(
                    0, // start row
                    0, // start column
                    sourceRange.RowCount,
                    sourceRange.ColumnCount);

                // Copy the source range to the target range.
                sourceRange.Copy(targetRange);

                // Save the new workbook as XLSX.
                destWorkbook.Save(destinationPath, SaveFormat.Xlsx);
                Console.WriteLine($"Range \"{rangeAddress}\" copied successfully to \"{destinationPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while copying the range:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
