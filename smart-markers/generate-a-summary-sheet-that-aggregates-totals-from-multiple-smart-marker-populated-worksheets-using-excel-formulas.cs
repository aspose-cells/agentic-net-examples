// Title: Create a summary worksheet that aggregates totals from multiple smart‑marker populated sheets using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# generate summary sheet that sums columns from multiple smart marker worksheets | How to use WorkbookDesigner to combine data from several worksheets into a total with Excel formulas in .NET | C# code to calculate total amount across different sheets populated by smart markers using Aspose.Cells | Sum values from multiple smart marker tables into a single summary worksheet with Aspose.Cells | Aspose.Cells example for aggregating data from two DataTables into a summary sheet using SUM formula
// Tags: smart markers data aggregation with WorkbookDesigner | summary worksheet SUM formula Aspose.Cells | multiple worksheets total calculation C# | populate Excel sheets from DataTable using smart markers | calculate formulas after processing smart markers Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerSummaryDemo
{
    // The example creates two DataTable objects (Sales1 and Sales2), adds three worksheets (Data1, Data2, Summary) to a Workbook, inserts smart‑marker rows (&=Item, &=Amount) into the data sheets, builds a summary sheet with the formula =SUM(Data1!B:B)+SUM(Data2!B:B) to total the Amount columns, processes the smart markers with WorkbookDesigner, recalculates all formulas, and saves the workbook as SummarySmartMarkers.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------
                // 1. Prepare sample data tables
                // -----------------------------
                DataTable sales1 = new DataTable("Sales1");
                sales1.Columns.Add("Item", typeof(string));
                sales1.Columns.Add("Amount", typeof(double));
                sales1.Rows.Add("Apple", 120.5);
                sales1.Rows.Add("Banana", 85.0);
                sales1.Rows.Add("Cherry", 47.25);

                DataTable sales2 = new DataTable("Sales2");
                sales2.Columns.Add("Item", typeof(string));
                sales2.Columns.Add("Amount", typeof(double));
                sales2.Rows.Add("Desk", 250.0);
                sales2.Rows.Add("Chair", 150.75);
                sales2.Rows.Add("Lamp", 60.0);

                // ---------------------------------
                // 2. Create a workbook with worksheets
                // ---------------------------------
                Workbook workbook = new Workbook();

                // Worksheet for first data set
                Worksheet wsData1 = workbook.Worksheets[0];
                wsData1.Name = "Data1";

                // Worksheet for second data set
                Worksheet wsData2 = workbook.Worksheets.Add("Data2");

                // Summary worksheet
                Worksheet wsSummary = workbook.Worksheets.Add("Summary");

                // -------------------------------------------------
                // 3. Insert smart markers into the data worksheets
                // -------------------------------------------------
                // Header row for Data1
                wsData1.Cells["A1"].PutValue("Item");
                wsData1.Cells["B1"].PutValue("Amount");
                // Smart marker row – will be expanded for each record
                wsData1.Cells["A2"].PutValue("&=Item");
                wsData1.Cells["B2"].PutValue("&=Amount");

                // Header row for Data2
                wsData2.Cells["A1"].PutValue("Item");
                wsData2.Cells["B1"].PutValue("Amount");
                // Smart marker row – will be expanded for each record
                wsData2.Cells["A2"].PutValue("&=Item");
                wsData2.Cells["B2"].PutValue("&=Amount");

                // -------------------------------------------------
                // 4. Build the summary sheet with Excel formulas
                // -------------------------------------------------
                wsSummary.Cells["A1"].PutValue("Total Amount");
                // Sum the entire Amount columns of both data sheets.
                // Text headers are ignored by SUM, so a simple column sum works.
                wsSummary.Cells["B1"].Formula = "=SUM(Data1!B:B)+SUM(Data2!B:B)";

                // -------------------------------------------------
                // 5. Process smart markers using WorkbookDesigner
                // -------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                // Attach the data tables; the table name is taken from DataTable.TableName
                designer.SetDataSource(sales1);
                designer.SetDataSource(sales2);
                // Process all smart markers – rows will be expanded automatically
                designer.Process();

                // -------------------------------------------------
                // 6. Calculate formulas (including the summary total)
                // -------------------------------------------------
                workbook.CalculateFormula();

                // -------------------------------------------------
                // 7. Save the result
                // -------------------------------------------------
                string outputPath = "SummarySmartMarkers.xlsx";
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
