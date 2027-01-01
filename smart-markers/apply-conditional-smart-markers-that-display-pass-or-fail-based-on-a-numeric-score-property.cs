// Title: Generate a Pass/Fail column in Excel using Aspose.Cells conditional smart markers with C#
// Common Searches: c# Aspose.Cells conditional smart marker to show Pass or Fail based on score | how to use IF function in Aspose.Cells smart markers for an Excel report | binding a DataTable to Aspose.Cells WorkbookDesigner for smart marker processing | create Excel template with dynamic result column using Aspose.Cells C# API | Aspose.Cells smart marker syntax for conditional text output
// Tags: Aspose.Cells IF smart marker syntax | WorkbookDesigner bind DataTable C# | Excel Pass Fail column generation Aspose.Cells | C# dynamic Excel template with smart markers | conditional text output Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

namespace ConditionalSmartMarkersDemo
{
    // The example builds an in‑memory Excel template, inserts smart markers for Name, Score, and a conditional Result column using `&=IF(Score>=60,"Pass","Fail")`, binds a DataTable of scores to a WorkbookDesigner, processes the markers, and saves the populated workbook as ConditionalSmartMarkersResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare sample data in a DataTable
                DataTable scoresTable = new DataTable("Scores");
                scoresTable.Columns.Add("Name", typeof(string));
                scoresTable.Columns.Add("Score", typeof(int));

                scoresTable.Rows.Add("Alice", 85);
                scoresTable.Rows.Add("Bob", 58);
                scoresTable.Rows.Add("Charlie", 73);
                scoresTable.Rows.Add("Diana", 45);
                scoresTable.Rows.Add("Ethan", 92);

                // 2. Create a workbook that will serve as the template
                //    The template contains smart markers that will be replaced with data.
                Workbook templateWorkbook = new Workbook();
                Worksheet sheet = templateWorkbook.Worksheets[0];
                sheet.Name = "Report";

                // Header row
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Score");
                sheet.Cells["C1"].PutValue("Result");

                // Data row with smart markers
                //   & = Name   -> simple smart marker
                //   & = Score  -> simple smart marker
                //   & = IF(Score>=60,"Pass","Fail") -> conditional smart marker
                sheet.Cells["A2"].PutValue("&=Name");
                sheet.Cells["B2"].PutValue("&=Score");
                sheet.Cells["C2"].PutValue("&=IF(Score>=60,\"Pass\",\"Fail\")");

                // 3. Bind the data source to the workbook designer
                WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);
                // The name of the data source (used in smart markers) defaults to the table name.
                // Here we use the DataTable directly; the designer will expose its columns.
                designer.SetDataSource(scoresTable);

                // 4. Process the smart markers – this will populate the worksheet.
                designer.Process();

                // 5. Save the resulting workbook
                string outputPath = "ConditionalSmartMarkersResult.xlsx";
                templateWorkbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Resulting data:");
                // Optional: display the generated rows in console
                for (int row = 1; row <= scoresTable.Rows.Count; row++)
                {
                    string name = sheet.Cells[row, 0].StringValue;
                    string score = sheet.Cells[row, 1].StringValue;
                    string result = sheet.Cells[row, 2].StringValue;
                    Console.WriteLine($"{name}\t{score}\t{result}");
                }
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
