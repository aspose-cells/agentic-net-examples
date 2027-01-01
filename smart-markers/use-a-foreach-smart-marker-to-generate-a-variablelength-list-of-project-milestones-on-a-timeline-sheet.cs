// Title: Generate a variable‑length project milestone timeline in Excel using a foreach smart marker with Aspose.Cells for .NET
// Common Searches: Aspose.Cells foreach smart marker example for dynamic timeline rows C# | How to bind a DataTable to an Excel template using WorkbookDesigner in C# | Create a milestone list in Excel with smart markers and auto‑fit columns Aspose.Cells | C# generate project schedule worksheet from DataTable using Aspose.Cells smart markers | Using foreach smart marker to repeat rows in an Aspose.Cells workbook
// Tags: foreach smart marker implementation Aspose.Cells | WorkbookDesigner data source binding C# | auto‑fit columns after processing smart markers | timeline worksheet generation Aspose.Cells | variable length rows Excel using smart markers

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerTimelineDemo
{
    // The sample creates a new workbook, adds a "Timeline" worksheet, and defines a template row with the foreach smart marker "&=Milestones" and "&=Milestones.Date". A DataTable containing milestone names and dates is bound to the workbook via WorkbookDesigner, which expands the template row for each record. After processing, columns are auto‑fitted and the workbook is saved as Timeline.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the generated workbook will be saved
            const string outputPath = "Timeline.xlsx";

            // 1. Create a new workbook and add a worksheet for the timeline
            Workbook workbook = new Workbook();
            Worksheet timelineSheet = workbook.Worksheets[0];
            timelineSheet.Name = "Timeline";

            // 2. Build the template with a foreach smart marker
            // Header row
            timelineSheet.Cells["A1"].PutValue("Milestone");
            timelineSheet.Cells["B1"].PutValue("Date");

            // Row that will be repeated for each milestone
            // The first cell contains the foreach marker "&=Milestones"
            // Subsequent cells reference fields of the current item
            timelineSheet.Cells["A2"].PutValue("&=Milestones");
            timelineSheet.Cells["B2"].PutValue("&=Milestones.Date");

            // 3. Prepare the data source (a DataTable) with a variable number of milestones
            DataTable milestonesTable = new DataTable("Milestones");
            milestonesTable.Columns.Add("Milestone", typeof(string));
            milestonesTable.Columns.Add("Date", typeof(DateTime));

            // Example data – you can add as many rows as needed
            milestonesTable.Rows.Add("Project Kick‑off", new DateTime(2024, 1, 15));
            milestonesTable.Rows.Add("Requirement Sign‑off", new DateTime(2024, 2, 10));
            milestonesTable.Rows.Add("Design Completion", new DateTime(2024, 3, 5));
            milestonesTable.Rows.Add("First Prototype", new DateTime(2024, 4, 20));
            milestonesTable.Rows.Add("Beta Release", new DateTime(2024, 6, 1));
            // You can dynamically populate this table from a database, file, etc.

            // 4. Bind the data source to the workbook using WorkbookDesigner
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            designer.SetDataSource(milestonesTable);
            // Process the smart markers – this will expand the template row for each milestone
            designer.Process();

            // 5. Optional: Auto‑fit columns for better appearance
            timelineSheet.AutoFitColumns();

            // 6. Save the resulting workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Timeline workbook generated successfully at '{outputPath}'.");
        }
    }
}
