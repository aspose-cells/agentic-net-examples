// Title: How to bind an IEnumerable collection to WorkbookDesigner for smart marker expansion across multiple worksheets in C# (Aspose.Cells)
// Common Searches: Aspose.Cells bind List<T> to WorkbookDesigner smart markers in C# | populate smart markers on several sheets using IEnumerable with WorkbookDesigner | C# example of SetDataSource for IEnumerable in Aspose.Cells smart markers | expand smart markers from a collection across multiple worksheets Aspose.Cells | using WorkbookDesigner to process smart markers from a List<Employee>
// Tags: WorkbookDesigner SetDataSource IEnumerable | Aspose.Cells smart markers across worksheets | C# List<Employee> data source for smart markers | smart marker expansion with Aspose.Cells | process smart markers workbook designer

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace WorkbookDesignerIEnumerableDemo
{
    // Simple POCO class representing a data record
    // The example creates a List<Employee>, adds smart marker placeholders to two worksheets, configures a WorkbookDesigner, binds the IEnumerable collection to the variable name "Employees" via SetDataSource, processes the smart markers to expand the data on both sheets, and saves the workbook as an XLSX file.
    public class Employee
    {
        public string Name { get; set; }
        public int Age { get; set; }
        public string Department { get; set; }

        public Employee(string name, int age, string department)
        {
            Name = name;
            Age = age;
            Department = department;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare the IEnumerable data source
                List<Employee> employees = new List<Employee>
                {
                    new Employee("Alice Johnson", 30, "Finance"),
                    new Employee("Bob Smith", 45, "Engineering"),
                    new Employee("Carol White", 28, "Marketing"),
                    new Employee("David Brown", 35, "Human Resources")
                };

                // 2. Create a new workbook and add smart markers
                Workbook workbook = new Workbook();
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Employees";

                // Header row
                sheet1.Cells["A1"].PutValue("Name");
                sheet1.Cells["B1"].PutValue("Age");
                sheet1.Cells["C1"].PutValue("Department");

                // Smart marker row – these will be expanded for each item in the collection
                sheet1.Cells["A2"].PutValue("&Employees.Name");
                sheet1.Cells["B2"].PutValue("&Employees.Age");
                sheet1.Cells["C2"].PutValue("&Employees.Department");

                // Add a second worksheet that also uses the same data source
                Worksheet sheet2 = workbook.Worksheets.Add("Summary");
                sheet2.Cells["A1"].PutValue("Employee List");
                sheet2.Cells["A2"].PutValue("&Employees.Name");
                sheet2.Cells["B2"].PutValue("&Employees.Department");

                // 3. Configure WorkbookDesigner
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = workbook
                };

                // Bind the IEnumerable collection to a variable name "Employees"
                designer.SetDataSource("Employees", employees);

                // 4. Process smart markers across all worksheets
                designer.Process();

                // 5. Save the result
                string outputPath = "EmployeesSmartMarkers.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
