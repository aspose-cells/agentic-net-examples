// Title: Embedding a structured reference formula in a smart‑marker table column with Aspose.Cells for .NET (C#)
// Common Searches: how to add a column formula to a smart marker table using Aspose.Cells C# | Aspose.Cells smart markers calculate tax column with structured reference | C# example of applying =[Salary]*0.2 formula in a ListObject during smart marker processing | using WorkbookDesigner to set formulas for expanded rows in Aspose.Cells | dynamic calculation of derived columns in Excel smart markers with Aspose.Cells .NET
// Tags: smart marker column formula Aspose.Cells | structured reference ListObject C# | dynamic tax calculation Excel Aspose.Cells | WorkbookDesigner formula processing | C# Aspose.Cells smart markers table

using System;
using System.Data;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace SmartMarkerFormulaDemo
{
    // This C# example creates an in‑memory workbook, defines a table with Name, Salary and Tax headers, inserts smart‑marker tags for Name and Salary, assigns a structured‑reference formula (=[Salary]*0.2) to the Tax column via the ListObject, supplies a DataTable as the data source, processes the smart markers with WorkbookDesigner, recalculates formulas, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a template workbook in memory
                Workbook templateWorkbook = new Workbook();
                Worksheet sheet = templateWorkbook.Worksheets[0];

                // 2. Set up header row
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Salary");
                sheet.Cells["C1"].PutValue("Tax");

                // 3. Insert smart markers for data rows (they will be expanded during processing)
                sheet.Cells["A2"].PutValue("&=Employees.Name");
                sheet.Cells["B2"].PutValue("&=Employees.Salary");
                // The Tax column will be calculated via a formula, so we leave the cell empty
                sheet.Cells["C2"].PutValue(string.Empty);

                // 4. Create a ListObject (table) that covers the header and the first data row.
                // The range will automatically expand when smart markers are processed.
                int listIndex = sheet.ListObjects.Add(0, 0, 1, 2, true);
                ListObject table = sheet.ListObjects[listIndex];
                table.ShowTotals = false; // No totals needed for this demo

                // 5. Add a formula to the Tax column that references the Salary column.
                // Using structured reference syntax: =[Salary]*0.2
                ListColumn taxColumn = table.ListColumns[2]; // Zero‑based index, third column
                taxColumn.Formula = "=[Salary]*0.2";

                // 6. Prepare the data source (DataTable) that matches the smart marker name "Employees"
                DataTable employees = new DataTable("Employees");
                employees.Columns.Add("Name", typeof(string));
                employees.Columns.Add("Salary", typeof(double));

                employees.Rows.Add("Alice", 5000);
                employees.Rows.Add("Bob", 7200);
                employees.Rows.Add("Charlie", 6100);

                // 7. Set the data source for the WorkbookDesigner
                WorkbookDesigner designer = new WorkbookDesigner();
                designer.Workbook = templateWorkbook;
                designer.SetDataSource(employees);

                // 8. Process the smart markers – this will populate rows and apply the column formula
                designer.Process();

                // 9. Recalculate all formulas to ensure the Tax column values are up‑to‑date
                designer.Workbook.CalculateFormula();

                // 10. Save the result to a file
                string outputPath = "SmartMarkerWithFormula.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // 11. Display the resulting data on the console for verification
                Worksheet resultSheet = designer.Workbook.Worksheets[0];
                Console.WriteLine("\nResulting Table:");
                for (int row = 0; row < resultSheet.Cells.MaxDataRow + 1; row++)
                {
                    string name = resultSheet.Cells[row, 0].StringValue;
                    string salary = resultSheet.Cells[row, 1].StringValue;
                    string tax = resultSheet.Cells[row, 2].StringValue;
                    Console.WriteLine($"{name}\t{salary}\t{tax}");
                }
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
