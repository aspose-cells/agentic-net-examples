// Title: Create a regional sales report with Aspose.Cells smart markers and add subtotal rows in C#
// Common Searches: Aspose.Cells C# group smart marker rows by region and calculate subtotals | How to insert subtotal rows after processing smart markers with WorkbookDesigner | C# example of sorting a DataTable and using smart markers to generate an Excel report | Add formatted subtotal rows per group in an Aspose.Cells worksheet | Generate sales report with region subtotals using Aspose.Cells smart markers
// Tags: smart markers grouping with subtotal rows | WorkbookDesigner data source sorting | insert rows programmatically Aspose.Cells | apply style to subtotal rows Excel | regional sales aggregation Aspose.Cells

using System;
using System.Data;
using System.Drawing;
using Aspose.Cells;

// The sample builds a DataTable of sales data, sorts it by region, and creates an Excel workbook using smart markers (&=SalesData.Region, &=SalesData.Sales). After WorkbookDesigner processes the markers, the code walks through the filled rows, inserts a subtotal row whenever the region changes (and after the final region), writes the region name with "Subtotal" and the summed sales amount, applies a bold green background style to each subtotal row, formats the header row, and saves the workbook as GroupedSalesReport.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Prepare sample sales data
            DataTable salesTable = new DataTable("SalesData");
            salesTable.Columns.Add("Region", typeof(string));
            salesTable.Columns.Add("Sales", typeof(double));

            salesTable.Rows.Add("North", 100.0);
            salesTable.Rows.Add("North", 150.0);
            salesTable.Rows.Add("South", 200.0);
            salesTable.Rows.Add("South", 120.0);
            salesTable.Rows.Add("East", 80.0);
            salesTable.Rows.Add("East", 70.0);
            salesTable.Rows.Add("West", 130.0);
            salesTable.Rows.Add("West", 90.0);

            // Sort data by Region to make grouping easier
            DataView view = new DataView(salesTable) { Sort = "Region ASC" };
            DataTable sortedTable = view.ToTable();

            // 2. Create a workbook template with smart markers
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Region");
            cells["B1"].PutValue("Sales");

            // Data rows with smart markers
            cells["A2"].PutValue("&=SalesData.Region");
            cells["B2"].PutValue("&=SalesData.Sales");

            // 3. Process smart markers using WorkbookDesigner
            WorkbookDesigner designer = new WorkbookDesigner
            {
                Workbook = workbook
            };
            designer.SetDataSource("SalesData", sortedTable);
            designer.Process();

            // 4. Insert subtotal rows per region
            int startDataRow = 1; // zero‑based index (row 2 in Excel)
            int totalRows = sortedTable.Rows.Count;
            int currentRow = startDataRow;
            string currentRegion = null;
            double regionSum = 0.0;

            while (currentRow < startDataRow + totalRows)
            {
                string region = cells[currentRow, 0].StringValue;
                double sales = cells[currentRow, 1].DoubleValue;

                if (currentRegion == null)
                {
                    currentRegion = region;
                }

                if (region != currentRegion)
                {
                    // Insert subtotal row before the new region starts
                    cells.InsertRows(currentRow, 1);
                    cells[currentRow, 0].PutValue($"{currentRegion} Subtotal");
                    cells[currentRow, 1].PutValue(regionSum);
                    ApplySubtotalStyle(workbook, currentRow);

                    // Adjust counters
                    currentRow++;          // move past the inserted subtotal row
                    totalRows++;           // total rows increased by one
                    currentRegion = region;
                    regionSum = 0.0;
                }

                regionSum += sales;
                currentRow++;
            }

            // Insert subtotal for the last region
            cells.InsertRows(currentRow, 1);
            cells[currentRow, 0].PutValue($"{currentRegion} Subtotal");
            cells[currentRow, 1].PutValue(regionSum);
            ApplySubtotalStyle(workbook, currentRow);

            // 5. Apply header style
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightYellow;
            headerStyle.Pattern = BackgroundType.Solid;
            cells.CreateRange("A1:B1").SetStyle(headerStyle);

            // 6. Save the result
            string outputPath = "GroupedSalesReport.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }

    // Helper to apply a simple style to subtotal rows
    private static void ApplySubtotalStyle(Workbook workbook, int rowIndex)
    {
        Style subtotalStyle = workbook.CreateStyle();
        subtotalStyle.Font.IsBold = true;
        subtotalStyle.ForegroundColor = Color.LightGreen;
        subtotalStyle.Pattern = BackgroundType.Solid;
        workbook.Worksheets[0].Cells.CreateRange(rowIndex, 0, 1, 2).SetStyle(subtotalStyle);
    }
}
