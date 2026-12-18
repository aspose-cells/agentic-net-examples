// Title: Preserve leading apostrophes in Excel cells when using WorkbookDesigner smart markers with Aspose.Cells for .NET
// Common Searches: Aspose.Cells WorkbookDesigner keep leading single quote in cell values | C# smart markers preserve apostrophe prefix in generated Excel file | disable QuotePrefixToStyle in Aspose.Cells to treat apostrophe as literal | how to prevent Aspose.Cells from stripping leading apostrophe during smart marker processing | example of using WorkbookDesigner with data containing leading apostrophes
// Tags: WorkbookDesigner QuotePrefixToStyle configuration | smart markers leading apostrophe handling | Aspose.Cells preserve Excel cell prefix | C# Aspose.Cells data source apostrophe | Excel export literal single quote Aspose

using System;
using System.Data;
using Aspose.Cells;

namespace WorkbookDesignerApostropheDemo
{
    // The example demonstrates how to set Workbook.Settings.QuotePrefixToStyle to false so that leading apostrophes are retained as literal characters when WorkbookDesigner processes smart markers. It creates a template, binds a DataTable with values that start with an apostrophe, processes the markers, outputs the resulting cell values, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and configure it to treat leading
                //    apostrophes as literal characters.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // When QuotePrefixToStyle is false, a leading single quote is kept
                // as part of the cell's string value instead of being interpreted
                // as a formatting flag.
                workbook.Settings.QuotePrefixToStyle = false;

                // ------------------------------------------------------------
                // 2. Build a simple template with a smart marker.
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Header
                sheet.Cells["A1"].PutValue("Name");

                // Smart marker that will be replaced by the data source values.
                // The marker syntax "&=Data.Name" tells WorkbookDesigner to insert
                // the value of the "Name" column from the data source named "Data".
                sheet.Cells["A2"].PutValue("&=Data.Name");

                // ------------------------------------------------------------
                // 3. Prepare a data source that contains values starting with an
                //    apostrophe. These values should appear in the final workbook
                //    exactly as they are (including the leading apostrophe).
                // ------------------------------------------------------------
                DataTable dataTable = new DataTable("Data");
                dataTable.Columns.Add("Name", typeof(string));

                // Add rows with leading apostrophes.
                dataTable.Rows.Add("'John");
                dataTable.Rows.Add("'Doe");
                dataTable.Rows.Add("'Alice");

                // ------------------------------------------------------------
                // 4. Set up WorkbookDesigner, bind the data source, and process.
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(dataTable);
                // Process the smart markers. The boolean parameter indicates whether
                // to preserve empty strings as nulls – we keep the default (false).
                designer.Process();

                // ------------------------------------------------------------
                // 5. Verify the result by reading back the populated cells.
                // ------------------------------------------------------------
                Console.WriteLine("Resulting cell values after processing:");
                for (int row = 1; row <= dataTable.Rows.Count; row++)
                {
                    string cellAddress = $"A{row + 1}";
                    string cellValue = sheet.Cells[cellAddress].StringValue;
                    Console.WriteLine($"{cellAddress}: {cellValue}");
                }

                // ------------------------------------------------------------
                // 6. Save the workbook to disk.
                // ------------------------------------------------------------
                string outputPath = "WorkbookDesigner_ApostropheDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Any unexpected exception will be printed to the console.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
