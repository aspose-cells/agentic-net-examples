// Title: How to group PivotTable date fields by month and year using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# group pivot table date field by month and year | Create PivotTable and group dates by years and months with Aspose.Cells in C# | Use PivotGroupByType to group dates in an Aspose.Cells PivotTable | Refresh pivot cache after grouping date fields in Aspose.Cells .NET | Add row, column, and data fields to an Aspose.Cells PivotTable using C#
// Tags: Aspose.Cells PivotTable date grouping | C# PivotGroupByType years months | Aspose.Cells modern PivotTableCreateOptions usage | refresh pivot cache after grouping Aspose.Cells | add row column data fields Aspose.Cells PivotTable

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, fills it with sample dates, categories, and amounts, adds a PivotTable, places the Date field in rows, Category in columns, and Amount in data, groups the Date field by years and months using PivotGroupByType, refreshes the pivot cache, and saves the file as GroupedDatePivot.xlsx.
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

            // Populate sample data with dates, categories and amounts
            cells["A1"].PutValue("Date");
            cells["B1"].PutValue("Category");
            cells["C1"].PutValue("Amount");

            DateTime baseDate = new DateTime(2021, 1, 1);
            Random rnd = new Random();

            for (int i = 0; i < 30; i++)
            {
                cells[i + 2, 0].PutValue(baseDate.AddDays(i));               // Date column
                cells[i + 2, 1].PutValue(i % 2 == 0 ? "A" : "B");           // Category column
                cells[i + 2, 2].PutValue(rnd.Next(10, 100));                // Amount column
            }

            // Create a pivot table using the modern overload
            PivotTableCreateOptions ptOptions = new PivotTableCreateOptions
            {
                // Preserve classic behavior (equivalent to the obsolete overload)
                IsXlsClassic = true
            };

            // Add the pivot table; this overload returns a PivotTable directly
            PivotTable pivotTable = worksheet.PivotTables.Add("=Sheet1!A1:C31", 4, 4, ptOptions);

            // Add fields to the pivot table
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Date");          // Date as row field
            pivotTable.AddFieldToArea(PivotFieldType.Column, "Category");  // Category as column field
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");      // Amount as data field

            // Group the Date field by Year and Month using the modern GroupBy method
            PivotField dateField = pivotTable.BaseFields[0];
            dateField.GroupBy(new PivotGroupByType[] { PivotGroupByType.Years, PivotGroupByType.Months }, 0, true);

            // Refresh the pivot cache to apply grouping
            pivotTable.PivotCache.Refresh();

            // Save the workbook
            string outputPath = "GroupedDatePivot.xlsx";
            try
            {
                // Ensure the directory exists
                string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Pivot table with grouped date fields saved to '{outputPath}'.");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Error saving workbook: {saveEx.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
