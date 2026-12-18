// Title: Place smart marker strings with array index placeholders into Excel cells using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells place smart marker &=Products[0].Name in a worksheet cell | How to use array index placeholders in Aspose.Cells smart markers | Binding a DataTable to smart markers with WorkbookDesigner in .NET | Process smart markers while preserving unknown markers in Aspose.Cells | Save Excel file after processing smart markers that contain array indexes in C#
// Tags: smart markers with explicit row index | WorkbookDesigner data source binding for smart markers | preserve unrecognized smart markers during processing | C# insert smart marker syntax into worksheet cell | Aspose.Cells generate Excel from DataTable using smart markers

using System;
using System.Data;
using Aspose.Cells;

// The example creates a DataTable of products, writes smart marker strings that include explicit array index placeholders (e.g., '&=Products[0].Name') into worksheet cells, binds the DataTable to the marker name with WorkbookDesigner, processes the markers while keeping any unknown markers, and saves the populated workbook as an Excel file.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Prepare a data source (DataTable) with sample data.
            // ------------------------------------------------------------
            DataTable dt = new DataTable("Products");
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Price", typeof(double));

            dt.Rows.Add("Laptop", 1299.99);
            dt.Rows.Add("Smartphone", 799.49);
            dt.Rows.Add("Tablet", 499.00);

            // ------------------------------------------------------------
            // 2. Create a new workbook and place smart marker strings
            //    that contain explicit array index placeholders.
            //    The syntax "&=Products[0].Name" tells Aspose.Cells to
            //    fetch the value from the first row (index 0) of the
            //    data source named "Products".
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Product Name");
            cells["B1"].PutValue("Price");

            // Smart markers with array index placeholders
            cells["A2"].PutValue("&=Products[0].Name");
            cells["B2"].PutValue("&=Products[0].Price");

            // Demonstrate a second placeholder for the next array element
            cells["A3"].PutValue("&=Products[1].Name");
            cells["B3"].PutValue("&=Products[1].Price");

            // And a third one
            cells["A4"].PutValue("&=Products[2].Name");
            cells["B4"].PutValue("&=Products[2].Price");

            // ------------------------------------------------------------
            // 3. Initialize WorkbookDesigner, bind the data source and
            //    process the smart markers.
            // ------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner();
            designer.Workbook = workbook;

            // Bind the DataTable to the name used in the markers ("Products")
            designer.SetDataSource("Products", dt);

            // Process the markers. The boolean parameter indicates that
            // unrecognized markers (if any) should be preserved.
            designer.Process(true);

            // ------------------------------------------------------------
            // 4. Save the result.
            // ------------------------------------------------------------
            string outputPath = "SmartMarkerArrayIndexDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Any exception is printed to the console – no failures are hidden.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
