using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

class Program
{
    static void Main()
    {
        // Input and output file paths
        string sourcePath = "source.xlsx";
        string destinationPath = "copied_range_protected.xlsx";

        // Define the range to copy (e.g., A1:C10)
        string rangeAddress = "A1:C10";

        // Password that will make the sheet read‑only
        string password = "ReadOnly123";

        // -----------------------------------------------------------------
        // Load the source workbook (ensure the file exists)
        // -----------------------------------------------------------------
        if (!File.Exists(sourcePath))
        {
            Console.WriteLine($"Source file not found: {sourcePath}");
            return;
        }

        Workbook sourceWorkbook;
        try
        {
            sourceWorkbook = new Workbook(sourcePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading source workbook '{sourcePath}': {ex.Message}");
            return;
        }

        // Get the first worksheet (or you could locate by name)
        Worksheet sourceSheet = sourceWorkbook.Worksheets[0];

        // Create a Range object for the specified address
        AsposeRange sourceRange;
        try
        {
            sourceRange = sourceSheet.Cells.CreateRange(rangeAddress);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error creating range '{rangeAddress}': {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // Create a new workbook that will receive the copied range
        // -----------------------------------------------------------------
        Workbook destinationWorkbook = new Workbook(); // contains one default sheet
        Worksheet destinationSheet = destinationWorkbook.Worksheets[0];
        destinationSheet.Name = "CopiedRange";

        // Copy the range to the destination sheet starting at cell A1 (row 0, column 0)
        try
        {
            // Create a target range with the same size as the source range
            AsposeRange targetRange = destinationSheet.Cells.CreateRange(
                0, 0, sourceRange.RowCount, sourceRange.ColumnCount);

            // Copy source range into the target range
            sourceRange.Copy(targetRange);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error copying range to destination workbook: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // Protect the destination sheet with a password (read‑only)
        // -----------------------------------------------------------------
        try
        {
            // The third parameter is the old password; not needed here, so pass empty string
            destinationSheet.Protect(ProtectionType.All, password, string.Empty);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error protecting worksheet: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // Save the new workbook
        // -----------------------------------------------------------------
        try
        {
            destinationWorkbook.Save(destinationPath, SaveFormat.Xlsx);
            Console.WriteLine($"Successfully copied range '{rangeAddress}' to '{destinationPath}' and protected the sheet with password.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving destination workbook: {ex.Message}");
        }
    }
}