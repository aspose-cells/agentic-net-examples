// Title: How to embed dynamic comments in Excel cells using Aspose.Cells smart markers and a DataTable (C#)
// Common Searches: Aspose.Cells C# add cell comment from DataTable using smart markers | populate Excel comment field with data source column Aspose.Cells | use WorkbookDesigner to set comment text via smart marker in .NET | dynamic Excel cell comments with &=Comment marker in Aspose.Cells | generate workbook with product comments from DataTable using smart markers
// Tags: smart markers comment insertion | WorkbookDesigner data binding comments | C# Aspose.Cells dynamic cell comments | Excel comment generation from DataTable | =&Comment smart marker usage

using System;
using System.Data;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace SmartMarkerCommentDemo
{
    // The example creates a DataTable containing Product, Price, and Comment columns, builds an Excel template with smart markers (&=Product, &=Price) in cells and a comment marker (&=Comment) attached to the product cell, binds the DataTable to the workbook via WorkbookDesigner, processes the smart markers to replace them with actual values, and saves the workbook as an .xlsx file with each product cell displaying a corresponding comment.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare the data source (DataTable) with fields for cell
                //    values and comment text.
                // ------------------------------------------------------------
                DataTable dataTable = new DataTable("Products");
                dataTable.Columns.Add("Product", typeof(string));
                dataTable.Columns.Add("Price", typeof(double));
                dataTable.Columns.Add("Comment", typeof(string));

                dataTable.Rows.Add("Apple", 1.20, "Fresh and crispy");
                dataTable.Rows.Add("Banana", 0.80, "Ripe and sweet");
                dataTable.Rows.Add("Orange", 1.50, "Juicy seasonal fruit");

                // ------------------------------------------------------------
                // 2. Create a workbook and set up the template sheet with
                //    smart markers for cell values and a comment.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Template";

                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");

                // Data rows using smart markers
                // The smart marker syntax "&=FieldName" tells Aspose.Cells to
                // replace the cell content with the value of the field.
                sheet.Cells["A2"].PutValue("&=Product");
                sheet.Cells["B2"].PutValue("&=Price");

                // Add a comment to the product cell. The comment's note also
                // contains a smart marker that will be replaced with the
                // comment text from the data source.
                int commentIndex = sheet.Comments.Add("A2");
                Comment productComment = sheet.Comments[commentIndex];
                productComment.Note = "&=Comment";

                // ------------------------------------------------------------
                // 3. Bind the data source to the workbook using WorkbookDesigner.
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                // Set the DataTable as the data source. The name of the data
                // source (optional) defaults to the table name.
                designer.SetDataSource(dataTable);

                // Process the smart markers – this will populate cells and
                // replace the comment marker with actual comment text.
                designer.Process();

                // ------------------------------------------------------------
                // 4. Save the resulting workbook.
                // ------------------------------------------------------------
                string outputPath = "SmartMarkerCommentsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file and verify that each product cell has a comment with the appropriate text.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
