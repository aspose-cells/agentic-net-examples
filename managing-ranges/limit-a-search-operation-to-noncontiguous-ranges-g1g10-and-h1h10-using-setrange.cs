// Title: How to limit Aspose.Cells Find to non‑contiguous ranges G1:G10 and H1:H10 using FindOptions.SetRange in C#
// Common Searches: Aspose.Cells FindOptions SetRange example for searching G1:G10 and H1:H10 in C# | search specific columns G and H only with Aspose.Cells Find method | limit Excel cell search to multiple non‑adjacent ranges using Aspose.Cells C# | C# code to find a value in non‑contiguous ranges with Aspose.Cells FindOptions | Aspose.Cells Find method with CellArea for non‑contiguous ranges
// Tags: FindOptions SetRange non‑contiguous ranges | CellArea range definition G1:G10 H1:H10 | search specific columns G H Aspose.Cells | C# Aspose.Cells limited Find scope | Excel workbook search limited to selected cell areas

using System;
using Aspose.Cells;

namespace AsposeCellsSearchNonContiguousRanges
{
    // The example creates a workbook, fills G1:G10 with "Item0"‑"Item9" and H1:H10 with "Value0"‑"Value9", defines two CellArea objects for those ranges, and uses FindOptions.SetRange to search for a given string first in G1:G10 and then in H1:H10. It reports the address of the found cell and saves the workbook as 'SearchNonContiguousRangesDemo.xlsx'.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "SearchNonContiguousRangesDemo.xlsx";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate data in columns G and H (the target ranges)
            for (int i = 0; i < 10; i++)
            {
                // G1:G10 will contain values "Item0".."Item9"
                sheet.Cells[i, 6].PutValue($"Item{i}");
                // H1:H10 will contain values "Value0".."Value9"
                sheet.Cells[i, 7].PutValue($"Value{i}");
            }

            // Populate some data outside the target ranges to demonstrate limitation
            sheet.Cells["A1"].PutValue("Item5");   // Same value as in G6 but outside the range
            sheet.Cells["B2"].PutValue("Value3"); // Same value as in H4 but outside the range

            // Define the search value we want to locate
            string searchValue = "Item5";

            // Prepare non‑contiguous ranges G1:G10 and H1:H10
            CellArea rangeG = CellArea.CreateCellArea(0, 6, 9, 6); // G1:G10
            CellArea rangeH = CellArea.CreateCellArea(0, 7, 9, 7); // H1:H10

            Cell foundCell = null;
            FindOptions findOptions = new FindOptions();

            try
            {
                // Search in the first range (G1:G10)
                findOptions.SetRange(rangeG);
                foundCell = sheet.Cells.Find(searchValue, null, findOptions);

                // If not found, search in the second range (H1:H10)
                if (foundCell == null)
                {
                    findOptions.SetRange(rangeH);
                    foundCell = sheet.Cells.Find(searchValue, null, findOptions);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during search: {ex.Message}");
            }

            if (foundCell != null)
            {
                Console.WriteLine($"Value \"{searchValue}\" found at address {foundCell.Name} within the specified ranges.");
            }
            else
            {
                Console.WriteLine($"Value \"{searchValue}\" was NOT found within the specified ranges.");
            }

            // Save the workbook so you can inspect the data if needed
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
