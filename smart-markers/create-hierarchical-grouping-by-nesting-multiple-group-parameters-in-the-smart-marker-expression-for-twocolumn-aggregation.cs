// Title: Generate an Excel report with hierarchical Region‑Country grouping and two‑column aggregation using Aspose.Cells Smart Markers in C#
// Common Searches: how to create hierarchical grouping with GroupBy smart marker in Aspose.Cells C# | Aspose.Cells smart marker example for grouping by Region and Country with sum and count | C# code to aggregate sales data by multiple columns using Aspose.Cells smart markers | using WorkbookDesigner to process nested GroupBy smart markers for Excel reports | generate Excel file with grouped totals using Aspose.Cells smart markers and DataTable
// Tags: GroupBy smart marker Aspose.Cells | hierarchical Excel grouping C# | two‑column aggregation Aspose.Cells | WorkbookDesigner smart marker processing | Excel report generation with DataTable C#

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The sample builds a DataTable containing Region, Country, and Amount columns, creates an in‑memory Excel template that uses the smart marker '&=GroupBy(Region, Country)' to group rows hierarchically, adds Country, SUM(Amount) and COUNT(Amount) markers, processes the template with WorkbookDesigner, and saves the resulting workbook showing grouped totals per region and country.
class Program
{
    static void Main()
    {
        const string templatePath = "SmartMarkerTemplate.xlsx";
        const string resultPath = "SmartMarkerResult.xlsx";

        try
        {
            // ------------------------------------------------------------
            // 1. Prepare sample data (DataTable) with two‑level hierarchy
            // ------------------------------------------------------------
            DataTable dt = new DataTable("Sales");
            dt.Columns.Add("Region", typeof(string));
            dt.Columns.Add("Country", typeof(string));
            dt.Columns.Add("Amount", typeof(double));

            dt.Rows.Add("North America", "USA", 1200.50);
            dt.Rows.Add("North America", "USA", 850.75);
            dt.Rows.Add("North America", "Canada", 430.00);
            dt.Rows.Add("Europe", "Germany", 980.20);
            dt.Rows.Add("Europe", "Germany", 1120.40);
            dt.Rows.Add("Europe", "France", 760.30);
            dt.Rows.Add("Asia", "Japan", 540.00);
            dt.Rows.Add("Asia", "China", 660.00);
            dt.Rows.Add("Asia", "China", 720.00);

            // ------------------------------------------------------------
            // 2. Create a workbook that will serve as the Smart Marker template
            // ------------------------------------------------------------
            Workbook templateWb = new Workbook();
            Worksheet sheet = templateWb.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Region");
            cells["B1"].PutValue("Country");
            cells["C1"].PutValue("Total Amount");
            cells["D1"].PutValue("Count");

            // Smart marker row – hierarchical grouping with two‑column aggregation
            cells["A2"].PutValue("&=GroupBy(Region, Country)");
            cells["B2"].PutValue("&=Country");
            cells["C2"].PutValue("&=SUM(Amount)");
            cells["D2"].PutValue("&=COUNT(Amount)");

            // Save the template (optional – useful for debugging)
            templateWb.Save(templatePath, SaveFormat.Xlsx);
            Console.WriteLine($"Template workbook saved to '{templatePath}'.");

            // ------------------------------------------------------------
            // 3. Process the smart markers using WorkbookDesigner
            // ------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner();

            // Use the in‑memory template workbook directly (avoids FileNotFoundException)
            designer.Workbook = templateWb;

            designer.SetDataSource(dt);
            designer.Process(); // generate the result

            // ------------------------------------------------------------
            // 4. Save the generated workbook
            // ------------------------------------------------------------
            designer.Workbook.Save(resultPath, SaveFormat.Xlsx);
            Console.WriteLine($"Result workbook with hierarchical grouping saved to '{resultPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
