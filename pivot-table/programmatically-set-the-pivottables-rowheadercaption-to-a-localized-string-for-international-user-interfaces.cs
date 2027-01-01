using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Settings;

namespace PivotRowHeaderCaptionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet (data sheet)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used for the pivot table
                // -----------------------------------------------------------------
                Cells cells = dataSheet.Cells;
                cells["A1"].PutValue("Country");
                cells["B1"].PutValue("City");
                cells["C1"].PutValue("Population");

                cells["A2"].PutValue("USA");
                cells["B2"].PutValue("New York");
                cells["C2"].PutValue(8500000);

                cells["A3"].PutValue("USA");
                cells["B3"].PutValue("Los Angeles");
                cells["C3"].PutValue(4000000);

                cells["A4"].PutValue("Japan");
                cells["B4"].PutValue("Tokyo");
                cells["C4"].PutValue(14000000);

                cells["A5"].PutValue("Japan");
                cells["B5"].PutValue("Osaka");
                cells["C5"].PutValue(2700000);

                // -----------------------------------------------------------------
                // 3. Add a new worksheet that will host the pivot table
                // -----------------------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets.Add("PivotTable");

                // -----------------------------------------------------------------
                // 4. Create the pivot table (source range, destination cell, name)
                // -----------------------------------------------------------------
                // Note: Use the correct overload without named parameters.
                int pivotIndex = pivotSheet.PivotTables.Add(
                    "=Data!A1:C5",   // source data range
                    "A3",            // destination cell
                    "PopulationPivot"); // table name

                PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

                // -----------------------------------------------------------------
                // 5. Configure the pivot table fields
                // -----------------------------------------------------------------
                // Row field – Country
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Country");
                // Column field – City
                pivotTable.AddFieldToArea(PivotFieldType.Column, "City");
                // Data field – Population (sum)
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Population");

                // -----------------------------------------------------------------
                // 6. Localize the Row Header Caption
                // -----------------------------------------------------------------
                // Example: Spanish localization
                string localizedRowHeader = "País";
                // If needed, retrieve a localized string from PivotGlobalizationSettings.
                // PivotGlobalizationSettings pg = new PivotGlobalizationSettings();
                // string localizedRowHeader = pg.GetTextOfRowLabels(); // hypothetical method
                pivotTable.RowHeaderCaption = localizedRowHeader;

                // Ensure the caption is visible (ShowHeaders is true by default)
                pivotTable.ShowHeaders = true;

                // -----------------------------------------------------------------
                // 7. Refresh and calculate the pivot table data
                // -----------------------------------------------------------------
                // RefreshData() is obsolete; use PivotCache.Refresh().
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // -----------------------------------------------------------------
                // 8. Save the workbook to a physical file
                // -----------------------------------------------------------------
                string outputPath = "PivotTable_With_LocalizedRowHeader.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Row header caption set to: \"{pivotTable.RowHeaderCaption}\"");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}