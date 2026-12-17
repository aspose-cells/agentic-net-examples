// Title: Calculate weighted average per row using formula smart markers in Aspose.Cells for C#
// Common Searches: aspnet calculate weighted average with smart markers in Aspose.Cells | C# Aspose.Cells formula smart marker referencing multiple fields | how to bind a DataTable to smart markers for row‑wise calculations in Aspose.Cells | Aspose.Cells weighted average formula using &= syntax in .NET | generate dynamic rows with smart markers and custom formulas in Aspose.Cells C#
// Tags: formula smart markers weighted average | Aspose.Cells WorkbookDesigner DataTable binding | C# smart marker row expansion | Excel weighted average calculation Aspose.Cells | smart marker formula referencing multiple fields

using System;
using System.Data;
using Aspose.Cells;

namespace WeightedAverageSmartMarkers
{
    // The example creates a DataTable containing items with two value/weight pairs, builds an Excel template with smart markers for each column, defines a formula smart marker that computes (Weight1*Value1 + Weight2*Value2)/(Weight1+Weight2) for every row, binds the DataTable to the workbook using WorkbookDesigner, processes the smart markers to expand rows and evaluate the formula, and saves the result as WeightedAverageResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------
                // 1. Prepare sample data source
                // -----------------------------
                DataTable dt = new DataTable("Items");
                dt.Columns.Add("Item", typeof(string));
                dt.Columns.Add("Value1", typeof(double));
                dt.Columns.Add("Weight1", typeof(double));
                dt.Columns.Add("Value2", typeof(double));
                dt.Columns.Add("Weight2", typeof(double));

                dt.Rows.Add("A", 80, 0.6, 70, 0.4);
                dt.Rows.Add("B", 55, 0.3, 90, 0.7);
                dt.Rows.Add("C", 40, 0.5, 60, 0.5);
                dt.Rows.Add("D", 95, 0.8, 85, 0.2);

                // ---------------------------------
                // 2. Create a template workbook
                // ---------------------------------
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "Template";

                // Header row
                ws.Cells["A1"].PutValue("Item");
                ws.Cells["B1"].PutValue("Value1");
                ws.Cells["C1"].PutValue("Weight1");
                ws.Cells["D1"].PutValue("Value2");
                ws.Cells["E1"].PutValue("Weight2");
                ws.Cells["F1"].PutValue("Weighted Avg");

                // Row 2 contains smart markers that will be expanded for each DataTable row
                // Note: Smart markers are prefixed with '&='
                ws.Cells["A2"].PutValue("&=Item");
                ws.Cells["B2"].PutValue("&=Value1");
                ws.Cells["C2"].PutValue("&=Weight1");
                ws.Cells["D2"].PutValue("&=Value2");
                ws.Cells["E2"].PutValue("&=Weight2");

                // Formula smart marker for weighted average:
                // WeightedAvg = (Weight1*Value1 + Weight2*Value2) / (Weight1 + Weight2)
                // The formula string must start with '=', and each field is referenced with '&='
                ws.Cells["F2"].Formula = "=(&=Weight1*Value1 + &=Weight2*Value2)/(&=Weight1 + &=Weight2)";

                // Define the smart marker range (the area that will be repeated)
                // The range includes the header row and the data row with smart markers.
                // Using the WorkbookDesigner, we will set the data source name to match the DataTable name.
                // No explicit range definition is required; the designer will detect the smart markers.

                // ---------------------------------
                // 3. Bind data source using WorkbookDesigner
                // ---------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(wb);
                // The DataTable name ("Items") will be used as the smart marker collection name.
                // Since we used simple field names without a collection prefix, we can bind directly.
                designer.SetDataSource(dt);
                // Process the smart markers – this expands the rows and evaluates the formula.
                designer.Process();

                // ---------------------------------
                // 4. Save the result
                // ---------------------------------
                string outputPath = "WeightedAverageResult.xlsx";
                wb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
