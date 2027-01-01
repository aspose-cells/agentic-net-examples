using System;
using System.Collections.Generic;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsNamedRangeFiltered
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "FilteredNamedRange.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate sample data (10 rows, 3 columns)
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 3; col++)
                    {
                        worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // 3. Hide some rows (rows 3 and 5 – zero‑based indices 2 and 4)
                worksheet.Cells.Rows[2].IsHidden = true; // Row 3
                worksheet.Cells.Rows[4].IsHidden = true; // Row 5

                // 4. Build a filtered address that excludes hidden rows.
                //    Since Cells.GetFilteredRange is unavailable in this version,
                //    we construct the address manually (e.g., "A1:C1,A3:C3,...").
                List<string> visibleAreas = new List<string>();
                for (int r = 0; r < 10; r++)
                {
                    if (!worksheet.Cells.Rows[r].IsHidden)
                    {
                        // Rows are 1‑based in addresses
                        visibleAreas.Add($"A{r + 1}:C{r + 1}");
                    }
                }

                string filteredAddress = string.Join(",", visibleAreas);

                if (string.IsNullOrEmpty(filteredAddress))
                {
                    Console.WriteLine("No visible cells were found in the specified range.");
                    return;
                }

                Console.WriteLine($"Filtered address (excluding hidden rows): {filteredAddress}");

                // 5. Create a Range object from the filtered address.
                AsposeRange visibleRange = workbook.Worksheets.CreateRange(filteredAddress, 0);

                // 6. Assign a name to the range.
                visibleRange.Name = "VisibleData";

                // 7. Demonstrate that the named range works:
                AsposeRange retrieved = workbook.Worksheets.GetRangeByName("VisibleData");
                Console.WriteLine($"First cell of named range '{retrieved.Name}' is: {retrieved[0, 0].StringValue}");

                // 8. Save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}