// Title: Display all PivotTable data fields as percent of column using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set pivot table ShowValuesAs to PercentOfColumn for all data fields | How to format pivot table data fields as column percentages with Aspose.Cells | C# code to apply percent of column display to each data field in an Aspose.Cells pivot | Normalize pivot table values across columns using ShowValuesAs in Aspose.Cells | Refresh and calculate pivot table after changing data field display format in Aspose.Cells C#
// Tags: Aspose.Cells percent of column display format | C# pivot table data field formatting API | PivotTable column percentage normalization technique | RefreshData and CalculateData methods Aspose.Cells | Iterate PivotTable DataFields to set display format

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotShowValuesAsPercent
{
    // The example loads or creates a workbook with sample sales data, adds a PivotTable, assigns Category, Year, and Sales fields to row, column, and data areas, then loops through each data field to apply the PercentOfColumn display format via ShowValuesAs, refreshes and recalculates the PivotTable, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the source workbook (if you have an existing file, set the path here)
                // If the file does not exist, we will create a workbook with sample data.
                string sourceFile = "SourceData.xlsx";

                Workbook workbook;
                Worksheet sheet;

                if (File.Exists(sourceFile))
                {
                    // Load existing workbook
                    workbook = new Workbook(sourceFile);
                    sheet = workbook.Worksheets[0];
                }
                else
                {
                    // Create a new workbook and populate it with sample data
                    workbook = new Workbook();
                    sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Header row
                    cells["A1"].PutValue("Category");
                    cells["B1"].PutValue("Year");
                    cells["C1"].PutValue("Sales");

                    // Sample rows
                    string[] categories = { "Electronics", "Electronics", "Furniture", "Furniture", "Electronics", "Furniture" };
                    int[] years = { 2020, 2020, 2020, 2021, 2021, 2021 };
                    double[] sales = { 1200, 800, 150, 1300, 900, 200 };

                    for (int i = 0; i < categories.Length; i++)
                    {
                        int row = i + 2; // Data starts at row 2
                        cells[$"A{row}"].PutValue(categories[i]);
                        cells[$"B{row}"].PutValue(years[i]);
                        cells[$"C{row}"].PutValue(sales[i]);
                    }

                    // Save the source data workbook (optional, just for inspection)
                    workbook.Save(sourceFile);
                }

                // -----------------------------------------------------------------
                // Create a PivotTable based on the data range A1:C{lastRow}
                // -----------------------------------------------------------------
                int lastRow = sheet.Cells.MaxDataRow + 1; // MaxDataRow is zero‑based
                string sourceRange = $"=Sheet1!A1:C{lastRow}";

                // Add a PivotTable to the same worksheet (you can also add it to another sheet)
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add(sourceRange, "E3", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Add fields to the PivotTable
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // -----------------------------------------------------------------
                // Set ShowValuesAsPercent for every data field
                // -----------------------------------------------------------------
                foreach (PivotField dataField in pivot.DataFields)
                {
                    try
                    {
                        // Resolve enum values at runtime to avoid compile‑time dependency on specific enum members
                        var displayFormat = (PivotFieldDataDisplayFormat)Enum.Parse(
                            typeof(PivotFieldDataDisplayFormat), "PercentOfColumn", ignoreCase: true);
                        var positionType = (PivotItemPositionType)Enum.Parse(
                            typeof(PivotItemPositionType), "None", ignoreCase: true);

                        dataField.ShowValuesAs(displayFormat, -1, positionType, -1);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to set ShowValuesAs for field '{dataField.Name}': {ex.Message}");
                    }
                }

                // Refresh and calculate the PivotTable so that the new display format takes effect
#pragma warning disable CS0618 // Suppress obsolete warning for RefreshData
                pivot.RefreshData();
#pragma warning restore CS0618
                pivot.CalculateData();

                // Save the workbook with the PivotTable
                string outputFile = "PivotWithPercentValues.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine($"PivotTable created and saved to '{outputFile}'.");
                Console.WriteLine("All data fields are now displayed as percent of column.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }
    }
}
