// Title: Apply a custom 0.00% percentage number format to a PivotTable data field using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set custom number format for pivot table values | format pivot table data as 0.00% percentage using Aspose.Cells | apply style to pivot table data body range in .NET | use PivotTableCreateOptions to keep classic layout in Aspose.Cells | C# example for saving pivot table workbook with custom formatting | how to display decimal rates as percentages in Aspose.Cells pivot
// Tags: custom number format pivot table Aspose.Cells | percentage format 0.00% pivot data C# | PivotTableCreateOptions classic layout | style pivot data body range | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotCustomNumberFormat
{
    // The example creates a workbook, populates it with category, year, and decimal rate data, adds a PivotTable using the non‑obsolete overload with classic layout, places the Rate field in the data area, refreshes and calculates the pivot, then applies a custom "0.00%" number format to every cell in the pivot's data body range before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data.
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Rate"); // Decimal values (e.g., 0.1234)

                string[] categories = { "A", "A", "B", "B", "C", "C" };
                int[] years = { 2020, 2021, 2020, 2021, 2020, 2021 };
                double[] rates = { 0.1234, 0.5678, 0.2345, 0.6789, 0.3456, 0.7890 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (1‑based)
                    cells[$"A{row}"].PutValue(categories[i]);
                    cells[$"B{row}"].PutValue(years[i]);
                    cells[$"C{row}"].PutValue(rates[i]); // Store as decimal
                }

                // 3. Add a PivotTable using the non‑obsolete overload.
                // Source range: =Sheet1!A1:C7
                // Destination top‑left cell: E3 (row index 2, column index 4)
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic layout behavior (equivalent to the obsolete overload)
                    IsXlsClassic = true
                };
                PivotTableCollection pivots = sheet.PivotTables;

                // The Add method with options returns a PivotTable object in recent API versions.
                PivotTable pivot = pivots.Add("=Sheet1!A1:C7", 2, 4, options);

                // 4. Configure the PivotTable fields.
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Rate");

                // 5. Refresh and calculate the PivotTable.
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // 6. Apply a custom number format ("0.00%") to the data area.
                CellArea dataArea = pivot.DataBodyRange;
                Style percentStyle = workbook.CreateStyle();
                percentStyle.Custom = "0.00%";

                for (int r = dataArea.StartRow; r <= dataArea.EndRow; r++)
                {
                    for (int c = dataArea.StartColumn; c <= dataArea.EndColumn; c++)
                    {
                        sheet.Cells[r, c].SetStyle(percentStyle);
                    }
                }

                // 7. Save the workbook.
                string outputPath = "PivotTable_CustomNumberFormat.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
