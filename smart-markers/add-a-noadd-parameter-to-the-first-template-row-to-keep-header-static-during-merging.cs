// Title: Use the ?noadd? smart marker option to keep a header row static when merging data with Aspose.Cells WorkbookDesigner in C#
// Common Searches: how to prevent row duplication with Aspose.Cells smart markers in C# | Aspose.Cells ?noadd? option example for keeping header static | merge a DataTable into an Excel template without adding extra header rows using WorkbookDesigner | C# code to keep first row unchanged during smart marker processing with Aspose.Cells | using ?noadd? smart marker to stop adding rows in Aspose.Cells template
// Tags: Aspose.Cells smart marker noadd option | keep header row unchanged Excel template | WorkbookDesigner merge DataTable C# | prevent duplicate rows Aspose.Cells | Excel template static header Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

// Demonstrates how to apply the "?noadd?" smart marker option to the first column of a template row so the header remains static while WorkbookDesigner merges a DataTable of employee records into an Excel workbook using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a template workbook with a header row and a smart marker row.
            // -----------------------------------------------------------------
            Workbook templateWorkbook = new Workbook();
            Worksheet sheet = templateWorkbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row (static, will not be duplicated)
            cells["A1"].PutValue("Employee Name");
            cells["B1"].PutValue("Joining Date");

            // Data row with smart markers.
            // The "?noadd?" option on the first column prevents the row from being added
            // when the data source has multiple records, keeping the header static.
            cells["A2"].PutValue("&=Employees.Name?noadd?");
            cells["B2"].PutValue("&=Employees.JoinDate");

            // -----------------------------------------------------------------
            // 2. Prepare the data source (DataTable) that will be merged into the template.
            // -----------------------------------------------------------------
            DataTable employeeTable = new DataTable("Employees");
            employeeTable.Columns.Add("Name", typeof(string));
            employeeTable.Columns.Add("JoinDate", typeof(DateTime));

            employeeTable.Rows.Add("Alice", new DateTime(2020, 1, 15));
            employeeTable.Rows.Add("Bob", new DateTime(2021, 6, 30));
            employeeTable.Rows.Add("Charlie", new DateTime(2022, 11, 5));

            // -----------------------------------------------------------------
            // 3. Use WorkbookDesigner to bind the data source and process the template.
            // -----------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);
            designer.SetDataSource(employeeTable);
            designer.Process(); // Merges data respecting the "?noadd?" option

            // -----------------------------------------------------------------
            // 4. Save the resulting workbook.
            // -----------------------------------------------------------------
            string outputPath = "MergedResult.xlsx";
            designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
