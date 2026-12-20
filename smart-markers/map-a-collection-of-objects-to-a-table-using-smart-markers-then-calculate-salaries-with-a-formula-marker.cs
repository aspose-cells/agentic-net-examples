// Title: Generate an Excel employee table from a C# List using Aspose.Cells smart markers and calculate total compensation with a formula marker
// Common Searches: C# Aspose.Cells bind a List<Employee> to smart markers and export to Excel | How to use formula markers in Aspose.Cells to add Salary and Bonus | Aspose.Cells WorkbookDesigner SetDataSource example for employee data in .NET | Calculate formulas after processing smart markers with Aspose.Cells | Create an Excel salary report using smart markers in C#
// Tags: Aspose.Cells smart markers data binding | formula marker total compensation calculation | WorkbookDesigner SetDataSource C# example | generate Excel from POCO collection Aspose.Cells | calculate formulas after smart marker processing

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace SmartMarkersSalaryDemo
{
    // Simple POCO representing an employee
    // The C# program builds an in‑memory workbook, places smart markers for Name, Age, Salary and a formula marker that adds Salary and Bonus, binds a List<Employee> to the marker name "Employees" via WorkbookDesigner, processes the markers, forces formula evaluation, prints the generated rows, and saves the file as SmartMarkersSalaryDemo.xlsx.
    public class Employee
    {
        public string Name { get; set; }
        public int Age { get; set; }
        public double Salary { get; set; }
        public double Bonus { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare sample data
                List<Employee> employees = new List<Employee>
                {
                    new Employee { Name = "Alice", Age = 30, Salary = 5000, Bonus = 500 },
                    new Employee { Name = "Bob",   Age = 35, Salary = 6200, Bonus = 620 },
                    new Employee { Name = "Carol", Age = 28, Salary = 4800, Bonus = 480 }
                };

                // 2. Create a workbook that will act as the template
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Employees";

                // Header row
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Age");
                sheet.Cells["C1"].PutValue("Salary");
                sheet.Cells["D1"].PutValue("Total Compensation");

                // Row with smart markers (starting at row 2)
                // & = smart marker for data binding
                // Formula marker: & = expression that will be turned into a formula
                sheet.Cells["A2"].PutValue("&=Employees.Name");
                sheet.Cells["B2"].PutValue("&=Employees.Age");
                sheet.Cells["C2"].PutValue("&=Employees.Salary");
                // Total = Salary + Bonus (formula marker)
                sheet.Cells["D2"].PutValue("&=Employees.Salary+Employees.Bonus");

                // 3. Bind the collection to the smart markers using WorkbookDesigner
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                // The name "Employees" used in the smart markers must match the data source name
                designer.SetDataSource("Employees", employees);
                designer.Process();

                // 4. Calculate all formulas (including the formula marker we added)
                workbook.CalculateFormula();

                // 5. Output some results to the console for verification
                Console.WriteLine("Generated Employee Salary Table:");
                for (int row = 1; row <= employees.Count; row++) // rows are 0‑based; data starts at row 2 (index 1)
                {
                    string name = sheet.Cells[row, 0].StringValue;
                    int age = (int)sheet.Cells[row, 1].IntValue;
                    double salary = sheet.Cells[row, 2].DoubleValue;
                    double total = sheet.Cells[row, 3].DoubleValue;

                    Console.WriteLine($"{name,-10} Age:{age,2} Salary:{salary,8:C} Total:{total,9:C}");
                }

                // 6. Save the workbook
                string outputPath = "SmartMarkersSalaryDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
