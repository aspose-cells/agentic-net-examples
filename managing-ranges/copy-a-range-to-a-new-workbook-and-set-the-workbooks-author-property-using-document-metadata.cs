// Title: Copy a worksheet range to a new Excel workbook and set the Author custom document property with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy range A1:C5 to a new workbook | how to add or update Author custom document property in an Excel file using Aspose.Cells | copy cells to a new workbook and set metadata with Aspose.Cells .NET | saving a temporary workbook to modify document properties with Aspose.Cells | C# example for copying a range and setting workbook author using Aspose.Cells
// Tags: range copy to new workbook Aspose.Cells | set custom document property Author Aspose.Cells | WorkbookMetadata update Excel metadata C# | temporary file handling for Excel metadata Aspose.Cells | copy cell range A1:C5 Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Metadata;

// The sample loads source.xlsx, copies the A1:C5 range into a newly created workbook, saves it to a temporary file, updates or adds the "Author" custom document property to "John Doe" using WorkbookMetadata, saves the final file as output.xlsx, and then deletes the temporary file.
class Program
{
    static void Main()
    {
        const string sourcePath = "source.xlsx";
        const string outputPath = "output.xlsx";
        const string tempPath = "temp_copy.xlsx";

        try
        {
            // Verify source file exists
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source file not found: {sourcePath}");
                return;
            }

            // Load the source workbook
            Workbook sourceWorkbook = new Workbook(sourcePath);
            Worksheet sourceWorksheet = sourceWorkbook.Worksheets[0];

            // Define the range to copy (A1:C5)
            Aspose.Cells.Range sourceRange = sourceWorksheet.Cells.CreateRange("A1:C5");

            // Create a new workbook and copy the range into it
            Workbook destinationWorkbook = new Workbook(); // default workbook with one worksheet
            Worksheet destinationWorksheet = destinationWorkbook.Worksheets[0];

            // Create a destination range with the same size as the source range
            Aspose.Cells.Range destRange = destinationWorksheet.Cells.CreateRange(
                0, 0, sourceRange.RowCount, sourceRange.ColumnCount);

            // Copy source range to destination range
            sourceRange.Copy(destRange);

            // Save to a temporary file for metadata manipulation
            destinationWorkbook.Save(tempPath, SaveFormat.Xlsx);

            // Set the author property using document metadata
            MetadataOptions metaOptions = new MetadataOptions(MetadataType.DocumentProperties);
            WorkbookMetadata metadata = new WorkbookMetadata(tempPath, metaOptions);

            try
            {
                // Add or update the "Author" custom document property
                if (metadata.CustomDocumentProperties["Author"] != null)
                {
                    metadata.CustomDocumentProperties["Author"].Value = "John Doe";
                }
                else
                {
                    metadata.CustomDocumentProperties.Add("Author", "John Doe");
                }

                // Save the final workbook with updated metadata
                metadata.Save(outputPath);
                Console.WriteLine($"Range successfully copied and author metadata set. Output file: {outputPath}");
            }
            catch (Exception metaEx)
            {
                Console.WriteLine("Metadata error: " + metaEx.Message);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
        finally
        {
            // Clean up the temporary file if it exists
            try
            {
                if (File.Exists(tempPath))
                {
                    File.Delete(tempPath);
                }
            }
            catch (Exception cleanupEx)
            {
                Console.WriteLine("Failed to delete temporary file: " + cleanupEx.Message);
            }
        }
    }
}
