// Title: Import an ArrayList into an Aspose.Cells worksheet starting at the third row with C#
// Common Searches: C# Aspose.Cells import ArrayList beginning at row 3 example | How to place ArrayList data into Excel worksheet starting from third row using Aspose.Cells | Aspose.Cells Cells.ImportArrayList offset row parameter C# | Importing a list of object arrays into Excel at a specific row with Aspose.Cells | Saving workbook after importing ArrayList and auto‑fitting columns in C#
// Tags: ImportArrayList row offset Aspose.Cells | C# Aspose.Cells import ArrayList to worksheet | Excel worksheet data import starting at specific row | Aspose.Cells auto fit columns after data import | Save workbook as XLSX using Aspose.Cells C# | ArrayList to Excel conversion Aspose.Cells

using System;
using System.Collections;
using Aspose.Cells;

namespace ImportArrayListExample
{
    // The example creates a new Workbook, builds an ArrayList of header and data rows, and uses Worksheet.Cells.ImportArrayList to insert the data into the first worksheet beginning at row index 2 (the third row) and column A. After importing, the columns are auto‑fitted and the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Prepare sample data in an ArrayList.
                // Each element of the ArrayList is an object array representing a row.
                ArrayList data = new ArrayList();

                // Header row
                data.Add(new object[] { "ID", "Name", "Score" });

                // Data rows
                data.Add(new object[] { 1, "Alice", 85 });
                data.Add(new object[] { 2, "Bob", 92 });
                data.Add(new object[] { 3, "Charlie", 78 });
                data.Add(new object[] { 4, "Diana", 90 });

                // Import the ArrayList into the worksheet starting at row 3 (zero‑based index 2) and column A (index 0)
                // The last parameter 'isVertical' is false because each object[] represents a row.
                worksheet.Cells.ImportArrayList(data, 2, 0, false);

                // Auto‑fit the columns to display the data nicely
                worksheet.AutoFitColumns();

                // Save the workbook to a file
                string outputPath = "ImportArrayListResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Data imported successfully. Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
