// Title: How to read the RefreshedByWho and RefreshDate of a PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get last refreshed user of a pivot table | retrieve pivot table refresh metadata with Aspose.Cells .NET | how to read RefreshedByWho property from a PivotTable in C# | C# Aspose.Cells example to obtain pivot table refresh date and user | access pivot table refresh information using Aspose.Cells API
// Tags: Aspose.Cells PivotTable refresh metadata | C# retrieve pivot table refreshed by user | Aspose.Cells read RefreshedByWho property | Aspose.Cells get RefreshDate of pivot | Aspose.Cells pivot table audit information

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates or loads an Excel workbook, adds a pivot table if needed, refreshes and calculates it to populate the RefreshedByWho and RefreshDate properties, then reads these properties from the first pivot table and writes the user name and refresh timestamp to the console.
class Program
{
    static void Main()
    {
        // Path to the workbook that will be used for the demo.
        // If the file does not exist we will create it with sample data and a pivot table.
        string workbookPath = "PivotDemo.xlsx";

        Workbook workbook;

        if (!System.IO.File.Exists(workbookPath))
        {
            // ------------------------------------------------------------
            // Create a new workbook with sample data and a pivot table.
            // ------------------------------------------------------------
            workbook = new Workbook();
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "Data";

            // Populate sample data.
            dataSheet.Cells["A1"].PutValue("Fruit");
            dataSheet.Cells["B1"].PutValue("Quantity");
            dataSheet.Cells["A2"].PutValue("Apple");
            dataSheet.Cells["B2"].PutValue(10);
            dataSheet.Cells["A3"].PutValue("Orange");
            dataSheet.Cells["B3"].PutValue(15);
            dataSheet.Cells["A4"].PutValue("Banana");
            dataSheet.Cells["B4"].PutValue(8);

            // Add a pivot table based on the sample data.
            // Source range: A1:B4, Destination cell: D1, Pivot name: FruitPivot
            int pivotIndex = dataSheet.PivotTables.Add("A1:B4", "D1", "FruitPivot");
            PivotTable pivot = dataSheet.PivotTables[pivotIndex];

            // Configure the pivot fields.
            pivot.AddFieldToArea(PivotFieldType.Row, 0);   // Fruit column as row field
            pivot.AddFieldToArea(PivotFieldType.Data, 1); // Quantity column as data field

            // Refresh and calculate to populate the RefreshedByWho property.
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the workbook for later runs.
            workbook.Save(workbookPath);
            Console.WriteLine($"Workbook '{workbookPath}' created with a pivot table.");
        }
        else
        {
            // Load the existing workbook.
            workbook = new Workbook(workbookPath);
        }

        // ------------------------------------------------------------
        // Access the first worksheet and its first pivot table.
        // ------------------------------------------------------------
        Worksheet sheet = workbook.Worksheets[0];

        if (sheet.PivotTables.Count == 0)
        {
            Console.WriteLine("No pivot tables found in the workbook.");
            return;
        }

        PivotTable pt = sheet.PivotTables[0];

        // Ensure the pivot table is refreshed so that the RefreshedByWho
        // property reflects the latest refresh operation.
        pt.RefreshData();
        pt.CalculateData();

        // Retrieve the required properties.
        string refreshedBy = pt.RefreshedByWho;   // The user who last refreshed the pivot.
        DateTime refreshDate = pt.RefreshDate;   // The date/time of the last refresh.

        // ------------------------------------------------------------
        // Output the information.
        // ------------------------------------------------------------
        Console.WriteLine($"Pivot Table Name : {pt.Name}");
        Console.WriteLine($"Last Refresh Date: {refreshDate}");
        Console.WriteLine($"Refreshed By      : {(string.IsNullOrEmpty(refreshedBy) ? "(unknown)" : refreshedBy)}");

        // Optionally, save the workbook again (e.g., after any modifications).
        workbook.Save(workbookPath);
    }
}
