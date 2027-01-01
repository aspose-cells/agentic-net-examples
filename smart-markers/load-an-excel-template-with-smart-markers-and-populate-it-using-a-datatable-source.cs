// Title: Load an Excel template containing smart markers and populate it from a DataTable using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells load Excel template with smart markers and fill from DataTable | How to bind a DataTable to WorkbookDesigner for smart marker processing in Aspose.Cells | Retrieve and display smart marker list before processing with Aspose.Cells WorkbookDesigner | Save processed smart marker workbook as .xlsx using Aspose.Cells C# | Match DataTable name with smart marker prefix in Aspose.Cells template
// Tags: WorkbookDesigner set DataTable source | process smart markers Aspose.Cells | detect smart markers in Excel template | save workbook as Xlsx with Aspose.Cells | smart marker prefix table name matching

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The example demonstrates loading an Excel template that contains smart markers, creating a WorkbookDesigner, optionally listing detected markers, building a DataTable named "Employees", assigning it as the data source (ensuring the table name matches the smart‑marker prefix), processing the markers to populate the workbook, and finally saving the result as an Xlsx file.
class Program
{
    static void Main(string[] args)
    {
        // Paths for the template and the output workbook.
        const string templatePath = "Template.xlsx";
        const string outputPath = "Result.xlsx";

        // Verify that the template file exists.
        if (!File.Exists(templatePath))
        {
            Console.WriteLine($"Error: Template file \"{templatePath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook that contains smart markers.
            Workbook workbook = new Workbook(templatePath);

            // Create a WorkbookDesigner instance and associate it with the loaded workbook.
            WorkbookDesigner designer = new WorkbookDesigner(workbook);

            // OPTIONAL: Display the smart markers that were detected in the template.
            string[] markers = designer.GetSmartMarkers();
            Console.WriteLine("Detected smart markers:");
            foreach (string marker in markers)
            {
                Console.WriteLine($"  {marker}");
            }

            // Build a DataTable that will be used as the data source for the smart markers.
            DataTable dataTable = new DataTable("Employees");
            dataTable.Columns.Add("Name", typeof(string));
            dataTable.Columns.Add("Age", typeof(int));
            dataTable.Columns.Add("JoinDate", typeof(DateTime));

            // Populate the DataTable with sample data.
            dataTable.Rows.Add("John Doe", 30, new DateTime(2020, 1, 15));
            dataTable.Rows.Add("Jane Smith", 28, new DateTime(2021, 6, 1));
            dataTable.Rows.Add("Bob Johnson", 45, new DateTime(2019, 11, 23));

            // Assign the DataTable as the data source for the designer.
            // The table name ("Employees") must match the smart marker prefix used in the template,
            // e.g., &Employees.Name, &Employees.Age, &Employees.JoinDate.
            designer.SetDataSource(dataTable);

            // Process the smart markers and populate the workbook with data.
            designer.Process();

            // Save the populated workbook to the specified output file.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Successfully saved the populated workbook to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
