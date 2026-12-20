// Title: Generate a summary worksheet that totals smart‑marker data from multiple sheets using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells sum values from smart marker generated worksheets | How to create a summary sheet with SUM formulas for smart marker tables in Aspose.Cells | Aggregating Q1 and Q2 smart marker data into a single totals sheet using WorkbookDesigner | Calculate grand totals across multiple sheets after processing smart markers in Aspose.Cells | Use Excel formulas to reference other worksheets in Aspose.Cells after smart marker processing
// Tags: smart markers aggregate totals with WorkbookDesigner | cross-sheet summation Aspose.Cells C# | populate multiple tables using WorkbookDesigner | compute overall totals across multiple sheets Aspose.Cells | create summary tab after smart marker processing

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerSummaryDemo
{
    // The example builds a DataSet with two sales tables (Q1 and Q2), defines a workbook template containing smart markers for each quarter, processes the markers with WorkbookDesigner, adds a Summary worksheet that uses cross‑sheet SUM formulas to total Quantity and Amount columns from the Q1 and Q2 sheets, calculates all formulas, saves the file as SummarySmartMarkers.xlsx, and prints the aggregated totals to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Prepare sample data in a DataSet (two tables)
            // ------------------------------------------------------------
            DataSet ds = new DataSet();

            // Table for Quarter 1
            DataTable dtQ1 = new DataTable("SalesQ1");
            dtQ1.Columns.Add("Product", typeof(string));
            dtQ1.Columns.Add("Quantity", typeof(int));
            dtQ1.Columns.Add("Amount", typeof(double));

            dtQ1.Rows.Add("Apple", 120, 360.0);
            dtQ1.Rows.Add("Banana", 80, 160.0);
            dtQ1.Rows.Add("Orange", 150, 450.0);
            ds.Tables.Add(dtQ1);

            // Table for Quarter 2
            DataTable dtQ2 = new DataTable("SalesQ2");
            dtQ2.Columns.Add("Product", typeof(string));
            dtQ2.Columns.Add("Quantity", typeof(int));
            dtQ2.Columns.Add("Amount", typeof(double));

            dtQ2.Rows.Add("Apple", 130, 390.0);
            dtQ2.Rows.Add("Banana", 90, 180.0);
            dtQ2.Rows.Add("Orange", 140, 420.0);
            ds.Tables.Add(dtQ2);

            // ------------------------------------------------------------
            // 2. Create a workbook template with smart markers
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            // Remove the default sheet (we will add our own)
            workbook.Worksheets.Clear();

            // Worksheet for Q1 data
            Worksheet wsQ1 = workbook.Worksheets.Add("Q1");
            Cells cellsQ1 = wsQ1.Cells;

            // Header row
            cellsQ1["A1"].PutValue("Product");
            cellsQ1["B1"].PutValue("Quantity");
            cellsQ1["C1"].PutValue("Amount");

            // Smart markers start at row 2
            // &="&=SalesQ1.Product" will repeat for each row in the table
            cellsQ1["A2"].PutValue("&=SalesQ1.Product");
            cellsQ1["B2"].PutValue("&=SalesQ1.Quantity");
            cellsQ1["C2"].PutValue("&=SalesQ1.Amount");

            // Worksheet for Q2 data
            Worksheet wsQ2 = workbook.Worksheets.Add("Q2");
            Cells cellsQ2 = wsQ2.Cells;

            cellsQ2["A1"].PutValue("Product");
            cellsQ2["B1"].PutValue("Quantity");
            cellsQ2["C1"].PutValue("Amount");

            cellsQ2["A2"].PutValue("&=SalesQ2.Product");
            cellsQ2["B2"].PutValue("&=SalesQ2.Quantity");
            cellsQ2["C2"].PutValue("&=SalesQ2.Amount");

            // ------------------------------------------------------------
            // 3. Process smart markers using WorkbookDesigner
            // ------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            designer.SetDataSource(ds);
            designer.Process();

            // ------------------------------------------------------------
            // 4. Add a Summary worksheet and aggregate totals using formulas
            // ------------------------------------------------------------
            Worksheet wsSummary = workbook.Worksheets.Add("Summary");
            Cells cellsSummary = wsSummary.Cells;

            // Titles
            cellsSummary["A1"].PutValue("Metric");
            cellsSummary["B1"].PutValue("Q1 Total");
            cellsSummary["C1"].PutValue("Q2 Total");
            cellsSummary["D1"].PutValue("Grand Total");

            // Quantity totals
            cellsSummary["A2"].PutValue("Quantity");
            cellsSummary["B2"].Formula = "=SUM(Q1!B2:B1000)"; // B column holds Quantity in Q1
            cellsSummary["C2"].Formula = "=SUM(Q2!B2:B1000)"; // B column holds Quantity in Q2
            cellsSummary["D2"].Formula = "=B2+C2";

            // Amount totals
            cellsSummary["A3"].PutValue("Amount");
            cellsSummary["B3"].Formula = "=SUM(Q1!C2:C1000)"; // C column holds Amount in Q1
            cellsSummary["C3"].Formula = "=SUM(Q2!C2:C1000)"; // C column holds Amount in Q2
            cellsSummary["D3"].Formula = "=B3+C3";

            // ------------------------------------------------------------
            // 5. Calculate all formulas
            // ------------------------------------------------------------
            workbook.CalculateFormula();

            // ------------------------------------------------------------
            // 6. Save the workbook
            // ------------------------------------------------------------
            string outputPath = "SummarySmartMarkers.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }

            // Optional: display calculated summary values in console
            Console.WriteLine("\n--- Summary Values ---");
            Console.WriteLine($"Total Quantity Q1: {cellsSummary["B2"].Value}");
            Console.WriteLine($"Total Quantity Q2: {cellsSummary["C2"].Value}");
            Console.WriteLine($"Grand Total Quantity: {cellsSummary["D2"].Value}");
            Console.WriteLine($"Total Amount Q1: {cellsSummary["B3"].Value}");
            Console.WriteLine($"Total Amount Q2: {cellsSummary["C3"].Value}");
            Console.WriteLine($"Grand Total Amount: {cellsSummary["D3"].Value}");
        }
    }
}
