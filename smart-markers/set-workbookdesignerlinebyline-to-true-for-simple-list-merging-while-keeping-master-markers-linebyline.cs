// Title: Enable WorkbookDesigner.LineByLine to keep master rows while expanding list smart markers in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set WorkbookDesigner LineByLine true for list smart markers | preserve header row when expanding smart marker list with WorkbookDesigner | line‑by‑line processing of smart markers using Aspose.Cells .NET example | generate employee report with smart markers and line‑by‑line mode in C# | how to use WorkbookDesigner LineByLine property in Aspose.Cells
// Tags: WorkbookDesigner line-by-line processing | list smart markers Aspose.Cells | preserve master rows Excel smart markers | C# employee report Aspose.Cells example | smart marker list expansion with LineByLine

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace WorkbookDesignerLineByLineDemo
{
    // Simple data class representing an employee
    // This C# example demonstrates how to set WorkbookDesigner.LineByLine to true so that list smart markers are processed row by row, keeping the static master marker intact. It creates a workbook, adds a master title and list markers for employee data, binds a List<Employee> as the data source, processes the markers, and saves the generated report as an XLSX file.
    public class Employee
    {
        public string Name { get; set; }
        public int Age { get; set; }
        public string Department { get; set; }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // ------------------------------------------------------------
                // 2. Insert master marker (static text) and list smart markers.
                //    The smart markers are placed on a single row; Aspose.Cells
                //    will expand this row for each item in the data source.
                // ------------------------------------------------------------
                cells["A1"].PutValue("Employee Report");                     // Master marker (static)
                cells["A2"].PutValue("&=Employees.Name");                    // List marker – Name
                cells["B2"].PutValue("&=Employees.Age");                     // List marker – Age
                cells["C2"].PutValue("&=Employees.Department");              // List marker – Department

                // ------------------------------------------------------------
                // 3. Prepare a simple list of employees as the data source.
                // ------------------------------------------------------------
                List<Employee> employees = new List<Employee>
                {
                    new Employee { Name = "John Doe", Age = 30, Department = "Sales" },
                    new Employee { Name = "Jane Smith", Age = 28, Department = "HR" },
                    new Employee { Name = "Bob Johnson", Age = 45, Department = "IT" }
                };

                // ------------------------------------------------------------
                // 4. Configure WorkbookDesigner.
                //    - Assign the workbook.
                //    - Set LineByLine to true to process markers line‑by‑line.
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = workbook,
                    LineByLine = true // Explicitly enable line‑by‑line processing
                };

                // Bind the list to the marker name "Employees".
                designer.SetDataSource("Employees", employees);

                // ------------------------------------------------------------
                // 5. Process the smart markers and generate the final sheet.
                // ------------------------------------------------------------
                designer.Process();

                // ------------------------------------------------------------
                // 6. Save the output workbook.
                // ------------------------------------------------------------
                string outputFile = "EmployeeReport_LineByLine.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors without hiding them.
                Console.Error.WriteLine("An error occurred while generating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
