// Title: How to use the &IF smart marker in Aspose.Cells for .NET to show Excel values only when they exceed a threshold
// Common Searches: Aspose.Cells C# example using &IF smart marker to display values greater than a specific number | Conditional smart marker syntax in Aspose.Cells to hide Excel cells when score is below 80 | Generate Excel report with Aspose.Cells WorkbookDesigner and filter rows using IF smart marker | C# code sample for applying threshold logic with smart markers in Aspose.Cells | How to hide low scores in Excel using Aspose.Cells smart marker IF function
// Tags: Aspose.Cells IF smart marker syntax | conditional smart marker Excel C# | WorkbookDesigner threshold filtering | C# generate Excel with smart markers | Excel &IF function Aspose.Cells | smart marker conditional display | Aspose.Cells DataTable data source example

using System;
using System.Data;
using Aspose.Cells;

// The sample creates an Excel workbook, adds smart markers where the Score column uses the &IF function to output the score only if it is greater than 80, binds a DataTable of student names and scores as the data source, processes the markers with WorkbookDesigner, and saves the result as SmartMarkerIfDemo.xlsx.
class Program
{
    static void Main()
    {
        const string outputPath = "SmartMarkerIfDemo.xlsx";

        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Report";

            // Build the template with smart markers
            sheet.Cells["A1"].PutValue("Student Name");
            sheet.Cells["B1"].PutValue("Score (Only > 80)");

            // Smart markers: & = field value, &IF(condition, truePart, falsePart)
            sheet.Cells["A2"].PutValue("&=Name");
            sheet.Cells["B2"].PutValue("&IF(Score>80, Score, \"\")");

            // Prepare data source
            DataTable dt = new DataTable("Students");
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Score", typeof(int));

            dt.Rows.Add("Alice", 92);
            dt.Rows.Add("Bob", 76);
            dt.Rows.Add("Charlie", 85);
            dt.Rows.Add("Diana", 68);
            dt.Rows.Add("Ethan", 90); // corrected value

            // Process smart markers
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            designer.SetDataSource(dt);
            designer.Process();

            // Save the result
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
