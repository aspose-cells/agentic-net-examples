// Title: Use Aspose.Cells C# Smart Marker to Insert TODAY() Formula for Current Date in Excel
// Common Searches: how to insert a TODAY() formula using Aspose.Cells smart markers in C# | Aspose.Cells C# example for setting a cell formula via smart marker | populate current date in an Excel workbook with Aspose.Cells WorkbookDesigner | C# code to bind a DataTable to a smart marker that writes a formula | generate Excel file with dynamic date using Aspose.Cells smart marker
// Tags: Aspose.Cells smart marker formula insertion | C# WorkbookDesigner set cell formula | Excel TODAY() function via smart marker | dynamic date generation in Excel using Aspose.Cells | bind DataTable to smart marker Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

// The example creates a new workbook, places a smart marker '&=CurrentDate:Formula' in cell A1, provides a DataTable with the string "TODAY()" for the CurrentDate field, binds the table to a WorkbookDesigner, processes the smart marker so the cell's formula becomes TODAY(), and saves the result as SmartMarker_TodayFormula.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Template";

            // 2. Insert a smart marker that will be replaced by a formula.
            // The syntax "&=FieldName:Formula" tells the designer to set the cell's
            // formula to the value of the field. We will supply the value "TODAY()".
            sheet.Cells["A1"].PutValue("&=CurrentDate:Formula");

            // 3. Prepare a data source with a single column "CurrentDate"
            // containing the string "TODAY()". The designer will use this string
            // as the formula text.
            DataTable dt = new DataTable("Data");
            dt.Columns.Add("CurrentDate", typeof(string));
            DataRow row = dt.NewRow();
            row["CurrentDate"] = "TODAY()";
            dt.Rows.Add(row);

            // 4. Create a WorkbookDesigner, bind the data source and process the smart markers
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            designer.SetDataSource(dt);
            designer.Process();

            // 5. Verify that the cell now contains the TODAY() formula
            string formula = sheet.Cells["A1"].Formula;
            Console.WriteLine($"Cell A1 formula after processing: {formula}");

            // 6. Save the resulting workbook
            string outputPath = "SmartMarker_TodayFormula.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
