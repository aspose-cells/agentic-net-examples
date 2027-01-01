// Title: Disable automatic column width autofit for a PivotTable and apply custom widths using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# disable PivotTable column autofit on refresh | set fixed column widths for a PivotTable with Aspose.Cells .NET | prevent pivot table from auto‑resizing columns after RefreshData in C# | how to keep custom column sizing in an Aspose.Cells PivotTable | example of using AutofitColumnWidthOnUpdate property in Aspose.Cells
// Tags: Aspose.Cells PivotTable AutofitColumnWidthOnUpdate property | C# worksheet SetColumnWidth method Aspose.Cells | custom pivot table column sizing Aspose.Cells | Aspose.Cells PivotTable column width control | Aspose.Cells workbook save with custom pivot widths

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, fills it with sample data, adds a PivotTable, disables the AutofitColumnWidthOnUpdate property to stop automatic column resizing, sets explicit column widths for the pivot area, refreshes and calculates the pivot data, and saves the file as PivotAutoFitDisabled.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Populate sample data for the pivot table
        string[,] sampleData = new string[,]
        {
            { "Product", "Region", "Sales" },
            { "Apple",   "North",  "120" },
            { "Apple",   "South",  "150" },
            { "Banana",  "North",  "80"  },
            { "Banana",  "South",  "90"  },
            { "Cherry",  "North",  "60"  },
            { "Cherry",  "South",  "70"  }
        };

        for (int r = 0; r < sampleData.GetLength(0); r++)
        {
            for (int c = 0; c < sampleData.GetLength(1); c++)
            {
                cells[r, c].PutValue(sampleData[r, c]);
            }
        }

        // Add a pivot table that covers the data range
        PivotTableCollection pivots = sheet.PivotTables;
        int pivotIndex = pivots.Add("=Sheet1!$A$1:$C$7", "E2", "SalesPivot");
        PivotTable pivot = pivots[pivotIndex];

        // Add fields to the pivot table
        pivot.AddFieldToArea(PivotFieldType.Row, "Product");
        pivot.AddFieldToArea(PivotFieldType.Column, "Region");
        pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

        // ------------------------------------------------------------
        // Disable automatic column width fitting when the pivot updates
        // ------------------------------------------------------------
        pivot.AutofitColumnWidthOnUpdate = false;

        // Apply custom column widths to the pivot area (E, F, G columns)
        // Column indices are zero‑based: 4 = E, 5 = F, 6 = G
        sheet.Cells.SetColumnWidth(4, 20); // Product column
        sheet.Cells.SetColumnWidth(5, 15); // Region column
        sheet.Cells.SetColumnWidth(6, 12); // Sales column

        // Refresh the pivot data and calculate the results
        pivot.RefreshData();
        pivot.CalculateData();

        // Save the workbook
        string outputPath = "PivotAutoFitDisabled.xlsx";
        workbook.Save(outputPath);
        Console.WriteLine($"Workbook saved to {outputPath}");
    }
}
