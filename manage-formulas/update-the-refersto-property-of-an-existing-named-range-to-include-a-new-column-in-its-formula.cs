// Title: How to expand an existing named range by one column using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add a column to an existing named range | C# update RefersTo property of a named range to include next column | programmatically extend a named range address in an Aspose.Cells workbook | modify named range formula to cover additional columns with Aspose.Cells .NET | dynamic named range expansion using Aspose.Cells API in C#
// Tags: named range RefersTo update Aspose.Cells | extend named range column Aspose.Cells | modify named range address C# | Aspose.Cells dynamic range expansion | C# workbook named range manipulation

using System;
using System.IO;
using Aspose.Cells;

// The example loads or creates an Excel workbook, ensures data in column A, creates or retrieves a named range called "MyRange", calculates a new address that adds one column to the right of the current range, updates the named range's RefersTo formula with the new address, verifies the change, and saves the workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Path to the workbook file (will be created if it does not exist)
            string workbookPath = "NamedRangeUpdate.xlsx";

            Workbook workbook;

            // Load existing workbook or create a new one
            if (File.Exists(workbookPath))
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook \"{workbookPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook.");
            }

            // Access the first worksheet (default name is "Sheet1")
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Ensure there is some data in column A (rows 1‑3) so the named range makes sense
            cells["A1"].PutValue(10);
            cells["A2"].PutValue(20);
            cells["A3"].PutValue(30);

            // Create a named range called "MyRange" if it does not already exist
            Name namedRange;
            if (workbook.Worksheets.Names["MyRange"] == null)
            {
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                namedRange = workbook.Worksheets.Names[nameIndex];
                // Initial RefersTo points to column A only
                namedRange.RefersTo = $"={sheet.Name}!$A$1:$A$3";
                Console.WriteLine("Created named range \"MyRange\" with RefersTo: " + namedRange.RefersTo);
            }
            else
            {
                namedRange = workbook.Worksheets.Names["MyRange"];
                Console.WriteLine("Found existing named range \"MyRange\" with RefersTo: " + namedRange.RefersTo);
            }

            // Retrieve the current range(s) that the name refers to
            Aspose.Cells.Range[] ranges = namedRange.GetRanges();
            if (ranges == null || ranges.Length == 0)
            {
                Console.WriteLine("The named range does not refer to any concrete range. Exiting.");
                return;
            }

            // Work with the first range returned
            Aspose.Cells.Range currentRange = ranges[0];

            // Determine new address that includes one additional column to the right
            int firstRow = currentRange.FirstRow;          // zero‑based
            int firstCol = currentRange.FirstColumn;       // zero‑based
            int rowCount = currentRange.RowCount;
            int colCount = currentRange.ColumnCount;

            int newColCount = colCount + 1;
            int lastColIndex = firstCol + newColCount - 1; // zero‑based index of the new last column

            // Convert column indexes to Excel column letters
            string startCell = $"${CellsHelper.ColumnIndexToName(firstCol)}${firstRow + 1}";
            string endCell   = $"${CellsHelper.ColumnIndexToName(lastColIndex)}${firstRow + rowCount}";

            // Build the new RefersTo formula string
            string newRefersTo = $"={sheet.Name}!{startCell}:{endCell}";

            // Update the named range
            namedRange.RefersTo = newRefersTo;
            Console.WriteLine($"Updated \"MyRange\" RefersTo to: {namedRange.RefersTo}");

            // Verify by retrieving the range again
            Aspose.Cells.Range[] updatedRanges = namedRange.GetRanges();
            Console.WriteLine($"Updated range address: {updatedRanges[0].Address}");

            // Save the workbook
            workbook.Save(workbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{workbookPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
