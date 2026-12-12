// Title: Validate that Aspose.Cells Range.Address returns "A1:D4" after populating the range in C#
// Common Searches: how to get the address of a range after filling cells with Aspose.Cells in C# | Aspose.Cells C# verify that range address remains A1:D4 after data insertion | C# Aspose.Cells compare expected range address with actual Range.Address | retrieve and validate Excel range address using Aspose.Cells API
// Tags: Aspose.Cells range address verification | C# retrieve Range.Address property | Excel A1:D4 address check with Aspose.Cells | populate range and validate address Aspose.Cells | compare expected vs actual range address C#

using System;
using Aspose.Cells;

// The example creates a workbook, defines a range covering A1:D4, fills each cell with sample data, reads the Range.Address property, compares it to the expected "A1:D4" string, outputs success or failure, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Define the target address we expect after modifications
            const string expectedAddress = "A1:D4";

            // Create a range that initially covers A1:D4
            Aspose.Cells.Range range = cells.CreateRange("A1:D4");

            // Fill the range with sample data to demonstrate that modifications
            // do not affect the reported address
            int rowCount = range.RowCount;   // should be 4
            int columnCount = range.ColumnCount; // should be 4

            for (int r = 0; r < rowCount; r++)
            {
                for (int c = 0; c < columnCount; c++)
                {
                    // Put a simple value indicating its position
                    range[r, c].PutValue($"R{r + 1}C{c + 1}");
                }
            }

            // Retrieve the address after the modifications
            string actualAddress = range.Address;

            // Validate the address format
            if (string.Equals(actualAddress, expectedAddress, StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine($"SUCCESS: Range address matches expected value \"{expectedAddress}\".");
            }
            else
            {
                Console.WriteLine($"FAILURE: Range address \"{actualAddress}\" does not match expected \"{expectedAddress}\".");
            }

            // Optionally, save the workbook to verify the data visually
            string outputPath = "RangeAddressDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Any unexpected exception should be reported explicitly
            Console.WriteLine("An error occurred during execution:");
            Console.WriteLine($"{ex.GetType().FullName}: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
