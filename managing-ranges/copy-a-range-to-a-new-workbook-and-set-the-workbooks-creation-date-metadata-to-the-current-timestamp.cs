// Title: Copy a specific cell range to a new workbook and set the workbook creation date metadata using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy range A1:C5 to a new workbook and preserve formatting | How to set the CreatedTime property of an Excel file with Aspose.Cells .NET | Copy cells from one workbook to another and update document properties using Aspose.Cells | Programmatically assign current timestamp to workbook creation date in C# with Aspose.Cells | Create a new XLSX file from a range and set its creation date metadata
// Tags: copy cell range between workbooks Aspose.Cells | assign current timestamp to CreatedTime Aspose.Cells | Aspose.Cells document property manipulation | range.Copy API usage | save workbook with metadata Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCopyRange
{
    // The example loads a source XLSX file, defines a range (e.g., A1:C5), creates a new workbook, copies the range—including data, formulas, and formatting—to the new sheet, sets the destination workbook's BuiltInDocumentProperties.CreatedTime to DateTime.Now, and saves the result as a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the source and destination workbooks.
            // Adjust these paths as needed for your environment.
            string sourcePath = "source.xlsx";
            string destinationPath = "destination.xlsx";

            try
            {
                // -----------------------------------------------------------------
                // Verify that the source file exists to avoid FileNotFoundException.
                // -----------------------------------------------------------------
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Source file \"{sourcePath}\" not found.");
                    return;
                }

                // -----------------------------------------------------------------
                // 1. Load the source workbook.
                // -----------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceWorksheet = sourceWorkbook.Worksheets[0];

                // Define the range you want to copy.
                // Change the address as required.
                string rangeAddress = "A1:C5";

                // Use fully qualified type to avoid ambiguity with System.Range.
                Aspose.Cells.Range sourceRange = sourceWorksheet.Cells.CreateRange(rangeAddress);

                // -----------------------------------------------------------------
                // 2. Create a new workbook that will receive the copied range.
                // -----------------------------------------------------------------
                Workbook destinationWorkbook = new Workbook(); // contains one default worksheet
                Worksheet destinationWorksheet = destinationWorkbook.Worksheets[0];

                // Ensure the destination worksheet has enough rows/columns.
                // The CreateRange call will automatically expand the sheet if needed.
                Aspose.Cells.Range destinationRange = destinationWorksheet.Cells.CreateRange(rangeAddress);

                // -----------------------------------------------------------------
                // 3. Copy the range (including data, formulas, formatting, etc.).
                // -----------------------------------------------------------------
                sourceRange.Copy(destinationRange);

                // -----------------------------------------------------------------
                // 4. Set the workbook's creation date metadata to the current timestamp.
                // -----------------------------------------------------------------
                destinationWorkbook.BuiltInDocumentProperties.CreatedTime = DateTime.Now;

                // -----------------------------------------------------------------
                // 5. Save the new workbook.
                // -----------------------------------------------------------------
                destinationWorkbook.Save(destinationPath, SaveFormat.Xlsx);

                Console.WriteLine($"Range \"{rangeAddress}\" copied successfully to \"{destinationPath}\".");
                Console.WriteLine($"Creation date metadata set to {destinationWorkbook.BuiltInDocumentProperties.CreatedTime}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
