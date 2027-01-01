// Title: Show a custom message for an empty DataTable using the IF smart marker in Aspose.Cells for .NET (C#)
// Common Searches: how to use &If smart marker to display text when a DataTable has no rows in Aspose.Cells C# | Aspose.Cells conditional smart marker for empty collection example | C# generate Excel with Aspose.Cells and show 'no data' message using IF tag | smart marker IF syntax for checking Employees.Count=0 in Aspose.Cells | process empty DataTable with WorkbookDesigner and IF smart marker in .NET
// Tags: Aspose.Cells IF smart marker | C# empty DataTable handling in Excel template | conditional smart marker syntax Aspose.Cells | WorkbookDesigner data source empty collection | Excel template custom message for no rows | Aspose.Cells smart marker collection count check

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerIfEmptyCollectionDemo
{
    // The example creates an empty DataTable named "Employees", adds an IF smart marker that outputs "No employees found" when Employees.Count equals zero, binds the table to a WorkbookDesigner, processes the smart markers, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare the data source – an empty DataTable named "Employees"
                // -----------------------------------------------------------------
                DataTable employees = new DataTable("Employees");
                employees.Columns.Add("Name", typeof(string));
                employees.Columns.Add("Salary", typeof(double));
                // No rows are added – the collection is empty

                // ---------------------------------------------------------------
                // 2. Create a workbook that contains smart markers using the IF tag
                // ---------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Template";

                // Header
                sheet.Cells["A1"].PutValue("Employee List:");

                // IF smart marker – displays a custom message when the collection is empty
                // Syntax: &If(Condition, TrueText, FalseText)
                // Condition checks the count of the collection: Employees.Count=0
                sheet.Cells["A2"].PutValue("&If(Employees.Count=0, \"No employees found\", \"\")");

                // Row template for the collection – will be repeated for each row in the collection
                // These cells will be ignored when the collection is empty
                sheet.Cells["A3"].PutValue("&=Employees.Name");
                sheet.Cells["B3"].PutValue("&=Employees.Salary");

                // ---------------------------------------------------------------
                // 3. Bind the data source to the workbook designer and process smart markers
                // ---------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                // Set the DataTable as a data source; the name of the DataTable ("Employees")
                // is used in the smart markers.
                designer.SetDataSource(employees);
                designer.Process();

                // ---------------------------------------------------------------
                // 4. Save the resulting workbook
                // ---------------------------------------------------------------
                string outputPath = "SmartMarkerIfEmptyCollectionResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file to verify that the custom message is displayed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
