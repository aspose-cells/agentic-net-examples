using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // ------------------------------------------------------------
            // 2. Populate sample data (including headers).
            // ------------------------------------------------------------
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Product");
            cells["C1"].PutValue("Sales");

            string[,] sampleData = new string[,]
            {
                { "Fruit", "Apple",    "120" },
                { "Fruit", "Banana",   "80"  },
                { "Veg",   "Carrot",   "50"  },
                { "Veg",   "Broccoli", "70"  },
                { "Fruit", "Orange",   "90"  },
                { "Veg",   "Spinach",  "40"  }
            };

            for (int i = 0; i < sampleData.GetLength(0); i++)
            {
                cells[i + 1, 0].PutValue(sampleData[i, 0]); // Category
                cells[i + 1, 1].PutValue(sampleData[i, 1]); // Product
                cells[i + 1, 2].PutValue(int.Parse(sampleData[i, 2])); // Sales
            }

            // ------------------------------------------------------------
            // 3. Define a named range that covers the data block (including headers).
            //    Named range: SalesData -> Sheet1!$A$1:$C$7
            // ------------------------------------------------------------
            int lastRow = sampleData.GetLength(0) + 1; // +1 for header row
            string rangeAddress = $"$A$1:$C${lastRow}";

            // Add the name and set its reference
            NameCollection names = workbook.Worksheets.Names;
            int nameIndex = names.Add("SalesData");
            Name salesName = names[nameIndex];
            salesName.RefersTo = $"=Sheet1!{rangeAddress}";

            // ------------------------------------------------------------
            // 4. Add a PivotTable to the worksheet.
            //    Destination cell: E5 (row 4, column 4)
            // ------------------------------------------------------------
            PivotTableCreateOptions options = new PivotTableCreateOptions
            {
                IsXlsClassic = true // Preserve classic behavior
            };

            // The Add overload returns a PivotTable directly in recent versions
            PivotTable pivot = sheet.PivotTables.Add("=Sheet1!$A$1:$C$1", 4, 4, options);

            // ------------------------------------------------------------
            // 5. Set the PivotTable's data source to the named range.
            // ------------------------------------------------------------
            pivot.DataSource = new string[] { "SalesData" };

            // ------------------------------------------------------------
            // 6. Configure the PivotTable fields.
            // ------------------------------------------------------------
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Product");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // ------------------------------------------------------------
            // 7. Refresh and calculate the PivotTable.
            // ------------------------------------------------------------
            pivot.PivotCache.Refresh();
            pivot.CalculateData();

            // ------------------------------------------------------------
            // 8. Save the workbook.
            // ------------------------------------------------------------
            string outputPath = "PivotWithNamedRange.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}