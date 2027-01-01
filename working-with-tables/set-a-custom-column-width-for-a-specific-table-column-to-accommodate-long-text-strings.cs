// Title: How to set a custom column width for a specific table column using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set column width for a ListObject column | increase width of description column in an Excel workbook with Aspose.Cells | C# code to adjust column width for long text strings in Aspose.Cells tables | worksheet.Cells.SetColumnWidth by character count Aspose.Cells example | prevent text truncation by widening column B in Aspose.Cells .NET | custom column width for Excel table column using Aspose.Cells API
// Tags: Aspose.Cells column width API C# | worksheet.Cells.SetColumnWidth example | custom width for Excel table column | adjust ListObject column size Aspose | wide column for long description text

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject

// The sample creates a new workbook, defines a three‑column ListObject with header and data rows containing long description strings, then uses worksheet.Cells.SetColumnWidth to set the Description column (column B) to 30 characters, ensuring the text is fully visible, and saves the file as CustomColumnWidth.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate header row
            worksheet.Cells["A1"].PutValue("ID");
            worksheet.Cells["B1"].PutValue("Description");
            worksheet.Cells["C1"].PutValue("Quantity");

            // Populate sample data with long text strings
            worksheet.Cells["A2"].PutValue(1);
            worksheet.Cells["B2"].PutValue("This is a very long description that needs a wider column to be fully visible without truncation.");
            worksheet.Cells["C2"].PutValue(10);

            worksheet.Cells["A3"].PutValue(2);
            worksheet.Cells["B3"].PutValue("Another lengthy description that demonstrates how column width affects readability in the GridWeb control.");
            worksheet.Cells["C3"].PutValue(20);

            // Define the range that will become a table (ListObject)
            int firstRow = 0;      // zero‑based index for row 1
            int firstColumn = 0;   // zero‑based index for column A
            int totalRows = 3;     // rows 1‑3 (including header)
            int totalColumns = 3;  // columns A‑C

            // Add the table to the worksheet (hasHeaders = true)
            int tableIndex = worksheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
            ListObject table = worksheet.ListObjects[tableIndex];
            table.DisplayName = "SampleTable";

            // Set a custom column width for the "Description" column (column B, index 1)
            // Width is specified in characters; 30 characters is enough for the long text
            worksheet.Cells.SetColumnWidth(1, 30.0);

            // Save the workbook to a file
            string outputPath = "CustomColumnWidth.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
