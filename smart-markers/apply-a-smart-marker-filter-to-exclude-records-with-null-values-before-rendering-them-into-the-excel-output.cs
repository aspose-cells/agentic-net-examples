// Title: Filtering null rows from a DataTable before processing smart markers with Aspose.Cells WorkbookDesigner in C#
// Common Searches: C# filter DataTable rows with null values before using Aspose.Cells smart markers | How to exclude empty Name column when binding data to WorkbookDesigner | Aspose.Cells smart markers ignore rows with DBNull using DataView RowFilter | Remove null records from Excel template data source in .NET
// Tags: smart markers data filtering Aspose.Cells | WorkbookDesigner bind filtered DataTable | DataView RowFilter Excel smart markers | exclude null rows C# Aspose.Cells | Excel template smart markers null handling

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The example loads an Excel template containing smart markers, creates a DataTable with null values, uses a DataView.RowFilter to remove rows where the Name column is null or empty, binds the filtered DataTable to a WorkbookDesigner, processes the smart markers, and saves the final workbook as Output.xlsx.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // 1. Load the Excel template that contains smart markers.
            string templatePath = "Template.xlsx";
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Template file '{templatePath}' not found.");
                return;
            }

            Workbook workbook = new Workbook(templatePath);
            WorkbookDesigner designer = new WorkbookDesigner(workbook);

            // 2. Prepare the data source (DataTable) with some null values.
            DataTable employees = new DataTable("Employees");
            employees.Columns.Add("Name", typeof(string));
            employees.Columns.Add("Age", typeof(int));

            employees.Rows.Add("John", 30);                     // Normal row
            employees.Rows.Add(DBNull.Value, 25);               // Null Name
            employees.Rows.Add("Alice", DBNull.Value);          // Null Age
            employees.Rows.Add("Bob", 40);                      // Normal row

            // 3. Apply a filter to exclude records where Name is null or empty.
            DataView view = new DataView(employees);
            view.RowFilter = "Name IS NOT NULL AND Name <> ''";
            DataTable filteredEmployees = view.ToTable();

            // 4. Bind the filtered DataTable to the designer.
            designer.SetDataSource(filteredEmployees);

            // 5. Process the smart markers – this will generate the final sheet.
            designer.Process();

            // 6. Save the resulting workbook.
            string outputPath = "Output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
