// Title: How to format multiple pivot table header cells by display name in a loop using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get pivot table header cell by display name | Loop through pivot field display names and apply style with Aspose.Cells | Format pivot table row and column captions using Aspose.Cells .NET | Set background color and bold font for pivot table headers in C# | Programmatically retrieve and style pivot table header cells Aspose.Cells
// Tags: pivot header cell retrieval Aspose.Cells | style pivot table captions C# | loop over pivot fields for formatting .NET | apply background color to pivot headers Aspose.Cells | bold font for pivot field display names C#

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    // The example creates a workbook, adds sample data, builds a pivot table, assigns custom display names to row, column, and data fields, then loops through those display names, retrieves each header cell with GetCellByDisplayName, applies a light‑blue solid background and bold dark‑blue font, and saves the result as an Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data for the pivot table
                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Apple",  "North", "1200" },
                    { "Apple",  "South", "850"  },
                    { "Banana", "North", "950"  },
                    { "Banana", "South", "1100" },
                    { "Cherry", "North", "400"  },
                    { "Cherry", "South", "600"  }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[i + 2, 0].PutValue(data[i, 0]); // Product
                    cells[i + 2, 1].PutValue(data[i, 1]); // Region
                    cells[i + 2, 2].PutValue(Convert.ToDouble(data[i, 2])); // Sales
                }

                // 3. Add a pivot table based on the data range
                // Data range: A1:C7 (including header)
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // 4. Add fields to the pivot table
                // Row field: Product
                // Column field: Region
                // Data field: Sales
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Region");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // 5. Assign custom display names to the fields
                // Row field display name
                pivotTable.RowFields[0].DisplayName = "Item";
                // Column field display name
                pivotTable.ColumnFields[0].DisplayName = "Area";
                // Data field display name
                pivotTable.DataFields[0].DisplayName = "Total Sales";

                // 6. Refresh and calculate the pivot table so that cells are generated
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // 7. Define the list of display names whose header cells we want to format
                string[] headerDisplayNames = new string[]
                {
                    "Item",          // Row header
                    "Area",          // Column header
                    "Total Sales"   // Data header (value field caption)
                };

                // 8. Loop through each display name, retrieve the corresponding cell, and apply formatting
                foreach (string displayName in headerDisplayNames)
                {
                    Cell headerCell = pivotTable.GetCellByDisplayName(displayName);
                    if (headerCell != null)
                    {
                        // Retrieve the current style, modify it, and reassign
                        Style style = headerCell.GetStyle();

                        // Set a solid background with a distinct color
                        style.ForegroundColor = Color.LightBlue;
                        style.Pattern = BackgroundType.Solid;

                        // Make the font bold and change its color
                        style.Font.IsBold = true;
                        style.Font.Color = Color.DarkBlue;

                        // Apply the modified style back to the cell
                        headerCell.SetStyle(style);

                        Console.WriteLine($"Formatted header cell for \"{displayName}\" at {headerCell.Name}");
                    }
                    else
                    {
                        Console.WriteLine($"Warning: No cell found for display name \"{displayName}\".");
                    }
                }

                // 9. Save the workbook to verify the result
                string outputPath = "PivotHeaderFormattingDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
