// Title: How to insert a scalar variable marker (&=$VariableName) into a worksheet cell using Aspose.Cells Smart Markers in C#
// Common Searches: C# Aspose.Cells insert scalar smart marker into worksheet cell | using WorkbookDesigner to bind a variables worksheet for scalar markers in Aspose.Cells | Aspose.Cells smart marker syntax &=$VariableName example in C# code | populate an Excel cell with a scalar value from a variables sheet using Aspose.Cells | process smart markers to replace variable markers with values in a C# workbook
// Tags: scalar variable smart marker Aspose.Cells C# | WorkbookDesigner variables worksheet binding | insert &=$VariableName marker cell | process smart markers replace variable | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace VariableMarkerDemo
{
    // The example creates a new workbook, adds a "Variables" sheet containing a scalar variable (TotalAmount), places the smart marker "&=$TotalAmount" in cell A1 of a "Template" sheet, configures WorkbookDesigner to use the variables sheet, processes the markers to substitute the marker with the scalar value, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook.
                Workbook workbook = new Workbook();

                // 2. Add a worksheet that will hold the scalar variables.
                //    The default name is "Sheet1", we rename it to "Variables".
                Worksheet variablesSheet = workbook.Worksheets[0];
                variablesSheet.Name = "Variables";

                //    Define a variable named "TotalAmount" with a scalar value.
                //    Convention: first column holds variable names, second column holds values.
                variablesSheet.Cells["A1"].PutValue("TotalAmount");
                variablesSheet.Cells["B1"].PutValue(12345.67); // scalar value

                // 3. Add a template worksheet where the variable marker will be placed.
                Worksheet templateSheet = workbook.Worksheets.Add("Template");
                //    Insert the variable marker. The syntax for a scalar variable is &=$VariableName
                templateSheet.Cells["A1"].PutValue("&=$TotalAmount");

                // 4. Create a WorkbookDesigner instance and bind it to the workbook.
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                //    Tell the designer which worksheet contains the variables.
                designer.VariablesWorksheetName = "Variables";

                // 5. Process the smart markers. This will replace the marker with the scalar value.
                designer.Process();

                // 6. Save the result to a file.
                string outputPath = "VariableMarkerResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Cell A1 in the 'Template' sheet now contains the scalar value:");
                Console.WriteLine($"A1 = {templateSheet.Cells["A1"].Value}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
