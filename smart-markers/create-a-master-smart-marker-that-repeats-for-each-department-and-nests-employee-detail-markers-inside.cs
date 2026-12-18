// Title: Generate master‑detail smart markers in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: how to implement master‑detail smart markers in Aspose.Cells C# | Aspose.Cells example for repeating rows per department with nested employee rows | binding a DataSet with parent‑child relation to smart markers using Aspose.Cells for .NET | C# code to create hierarchical smart markers in an Excel template with Aspose.Cells | Aspose.Cells smart marker syntax for master and detail tables
// Tags: Aspose.Cells WorkbookDesigner hierarchical data export | C# repeat rows using smart markers in Excel | nested smart markers for parent‑child tables Aspose.Cells | Excel template generation with master smart marker Aspose.Cells | DataSet relation binding to smart markers Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerMasterDetailDemo
{
    // The example builds an in‑memory Excel template with a master smart marker for departments and nested detail markers for employees, creates a DataSet containing Departments and Employees tables linked by DeptID, binds the DataSet to a WorkbookDesigner, processes the markers, and saves the populated workbook as MasterDetailSmartMarkers.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook that will serve as the template
                Workbook templateWorkbook = new Workbook();
                Worksheet sheet = templateWorkbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Build the template layout with smart markers
                // Header row
                cells["A1"].PutValue("Department");
                cells["B1"].PutValue("Employee Name");
                cells["C1"].PutValue("Employee Age");

                // Master row – repeats for each department
                cells["A2"].PutValue("&=Departments.DeptName");

                // Detail row – repeats for each employee within the current department
                cells["B3"].PutValue("&=Departments.Employees.Name");
                cells["C3"].PutValue("&=Departments.Employees.Age");

                // Optional: set a style to make the template clearer
                Style headerStyle = templateWorkbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                cells["A1"].SetStyle(headerStyle);
                cells["B1"].SetStyle(headerStyle);
                cells["C1"].SetStyle(headerStyle);

                // 3. Prepare the master‑detail data in a DataSet
                DataSet ds = new DataSet();

                // Departments table (master)
                DataTable deptTable = new DataTable("Departments");
                deptTable.Columns.Add("DeptID", typeof(int));
                deptTable.Columns.Add("DeptName", typeof(string));
                deptTable.Rows.Add(1, "Sales");
                deptTable.Rows.Add(2, "Engineering");
                deptTable.Rows.Add(3, "HR");
                ds.Tables.Add(deptTable);

                // Employees table (detail)
                DataTable empTable = new DataTable("Employees");
                empTable.Columns.Add("DeptID", typeof(int));
                empTable.Columns.Add("Name", typeof(string));
                empTable.Columns.Add("Age", typeof(int));
                empTable.Rows.Add(1, "Alice", 30);
                empTable.Rows.Add(1, "Bob", 28);
                empTable.Rows.Add(2, "Charlie", 35);
                empTable.Rows.Add(2, "David", 40);
                empTable.Rows.Add(2, "Eve", 29);
                empTable.Rows.Add(3, "Fiona", 32);
                ds.Tables.Add(empTable);

                // Define relation between Departments and Employees
                ds.Relations.Add("Dept_Employees",
                    deptTable.Columns["DeptID"],
                    empTable.Columns["DeptID"]);

                // 4. Show detected smart markers (optional, for debugging)
                WorkbookDesigner designerForMarkers = new WorkbookDesigner();
                designerForMarkers.Workbook = templateWorkbook;
                string[] markers = designerForMarkers.GetSmartMarkers();
                Console.WriteLine("Detected smart markers in the template:");
                foreach (string marker in markers)
                {
                    Console.WriteLine("  " + marker);
                }

                // 5. Bind the data source and process the smart markers
                WorkbookDesigner designer = new WorkbookDesigner();
                designer.Workbook = templateWorkbook;
                designer.SetDataSource(ds);
                designer.Process();

                // 6. Save the result
                string outputPath = Path.Combine(Environment.CurrentDirectory, "MasterDetailSmartMarkers.xlsx");
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Smart marker processing completed. Output saved to: {outputPath}");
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
