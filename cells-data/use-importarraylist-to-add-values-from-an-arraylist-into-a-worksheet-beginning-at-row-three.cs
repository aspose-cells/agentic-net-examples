using System;
using System.Collections;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Initialize a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Prepare sample data in an ArrayList
        ArrayList data = new ArrayList
        {
            "John",   // Row 3, Column A
            "Alice",  // Row 4, Column A
            "Bob",    // Row 5, Column A
            "Eve"     // Row 6, Column A
        };

        // Import the ArrayList into the worksheet starting at row 3 (zero‑based index 2), column 0 (A)
        // The last parameter 'true' means the data will be placed vertically (one value per row)
        sheet.Cells.ImportArrayList(data, 2, 0, true);

        // Optional: add a header in the first row for clarity
        sheet.Cells["A1"].PutValue("Name");
        sheet.Cells["A2"].PutValue("List starts here:");

        // Save the workbook to a file
        string outputPath = "ImportArrayListDemo.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}