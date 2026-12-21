// Title: Using the Formula Parameter with Smart Markers to Generate Row‑Specific Calculations in Aspose.Cells for .NET (C#)
// Common Searches: how to set a Formula parameter on a smart marker in Aspose.Cells C# | apply row‑level Excel formulas when expanding smart markers with a DataTable | calculate totals for each inserted row after processing smart markers in Aspose.Cells | use smart markers with a Formula parameter to compute B*C for each data row | Aspose.Cells smart marker example with formula recalculation after binding data
// Tags: smart marker formula parameter Aspose.Cells | row‑specific formula calculation Aspose.Cells | DataTable binding to smart markers C# | post‑processing formula recalculation Aspose.Cells | Excel total column generation using smart markers

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerFormulaDemo
{
    // The example creates an in‑memory Excel template containing smart markers, assigns a Formula parameter ("=B2*C2") to the Total column, binds a DataTable as the data source, processes the smart markers to insert rows, recalculates all formulas so each Total cell reflects its row's Quantity and Price, and saves the resulting workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a template workbook with smart markers.
            // -----------------------------------------------------------------
            Workbook templateWorkbook = new Workbook();
            Worksheet sheet = templateWorkbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Price");
            cells["D1"].PutValue("Total");

            // Row with smart markers.
            // Note the Formula parameter – it will be adjusted for each inserted row.
            cells["A2"].PutValue("&=Data.Item");
            cells["B2"].PutValue("&=Data.Quantity");
            cells["C2"].PutValue("&=Data.Price");
            // The formula uses relative references (B2*C2). Aspose.Cells will rewrite it for each row.
            cells["D2"].PutValue("&=Data.Total, Formula=\"=B2*C2\"");

            // Save the template to a memory stream (no physical file needed).
            using (MemoryStream templateStream = new MemoryStream())
            {
                templateWorkbook.Save(templateStream, SaveFormat.Xlsx);
                templateStream.Position = 0; // Reset stream position for reading.

                // -----------------------------------------------------------------
                // 2. Prepare the data source (DataTable).
                // -----------------------------------------------------------------
                DataTable dt = new DataTable("Data");
                dt.Columns.Add("Item", typeof(string));
                dt.Columns.Add("Quantity", typeof(int));
                dt.Columns.Add("Price", typeof(double));
                dt.Columns.Add("Total", typeof(double)); // Column exists but values are not required.

                dt.Rows.Add("Apple", 5, 1.20);
                dt.Rows.Add("Banana", 3, 0.80);
                dt.Rows.Add("Cherry", 10, 0.15);

                // -----------------------------------------------------------------
                // 3. Load the template into WorkbookDesigner and bind the data.
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner();
                designer.Workbook = new Workbook(templateStream);
                designer.SetDataSource(dt);
                designer.Process(); // Smart markers are replaced with data rows.

                // -----------------------------------------------------------------
                // 4. Calculate formulas so that the Total column shows computed values.
                // -----------------------------------------------------------------
                designer.Workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 5. Save the result and optionally display some values.
                // -----------------------------------------------------------------
                string outputPath = "SmartMarkerFormulaResult.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Result workbook saved to: {Path.GetFullPath(outputPath)}");

                // Display the generated rows in the console.
                Console.WriteLine("\nGenerated Data:");
                for (int row = 1; row <= dt.Rows.Count + 1; row++) // +1 for header
                {
                    string item = cells[$"A{row}"].StringValue;
                    string qty = cells[$"B{row}"].StringValue;
                    string price = cells[$"C{row}"].StringValue;
                    string total = cells[$"D{row}"].StringValue;
                    Console.WriteLine($"{item}\t{qty}\t{price}\t{total}");
                }
            }
        }
    }
}
