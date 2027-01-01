using System;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsTimelineJsonDemo
{
    // Simple POCO to hold timeline‑like information for demonstration purposes
    public class TimelineInfo
    {
        public string Name { get; set; } = string.Empty;
        public DateTime StartDate { get; set; }
        public DateTime EndDate { get; set; }
        public int Row { get; set; }
        public int Column { get; set; }
        // Timeline style placeholder – in a real scenario this would map to Aspose.Cells.TimelineStyle
        public string Style { get; set; } = string.Empty;
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a workbook with sample data and a PivotTable.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data: Date, Category, Amount
                cells["A1"].PutValue("Date");
                cells["B1"].PutValue("Category");
                cells["C1"].PutValue("Amount");

                DateTime start = new DateTime(2020, 1, 1);
                Random rnd = new Random();

                for (int i = 0; i < 30; i++)
                {
                    cells[i + 1, 0].PutValue(start.AddDays(i));
                    cells[i + 1, 1].PutValue("Category" + ((i % 5) + 1));
                    cells[i + 1, 2].PutValue(rnd.Next(100, 1000));
                }

                // Create a PivotTable based on the data range.
                string dataRange = sheet.Name + "!A1:C31";
                PivotTableCollection pivots = sheet.PivotTables;

                // Use the correct overload to add a PivotTable.
                int pivotIdx = pivots.Add(dataRange, "E3", "SalesPivot");
                PivotTable pivot = pivots[pivotIdx];

                // Configure the PivotTable (Date as row, Category as column, Sum of Amount as data)
                pivot.AddFieldToArea(PivotFieldType.Row, "Date");
                pivot.AddFieldToArea(PivotFieldType.Column, "Category");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // -----------------------------------------------------------------
                // 2. Create a TimelineInfo object to simulate a timeline.
                // -----------------------------------------------------------------
                TimelineInfo timeline = new TimelineInfo
                {
                    Name = "SalesTimeline",
                    StartDate = new DateTime(2020, 1, 1),
                    EndDate = new DateTime(2020, 1, 30),
                    Style = "Style1",
                    Row = 0,
                    Column = 0
                };

                // -----------------------------------------------------------------
                // 3. Serialize the TimelineInfo object to JSON.
                // -----------------------------------------------------------------
                string json = JsonSerializer.Serialize(timeline, new JsonSerializerOptions { WriteIndented = true });
                string jsonPath = "timeline.json";
                File.WriteAllText(jsonPath, json);
                Console.WriteLine($"TimelineInfo serialized to JSON and saved at: {Path.GetFullPath(jsonPath)}");

                // -----------------------------------------------------------------
                // 4. Programmatically modify the TimelineInfo properties.
                // -----------------------------------------------------------------
                timeline.StartDate = new DateTime(2020, 1, 10);
                timeline.EndDate = new DateTime(2020, 1, 20);
                timeline.Style = "Style2";
                timeline.Row = 5;
                timeline.Column = 0;

                // -----------------------------------------------------------------
                // 5. Serialize the modified TimelineInfo (optional, just to show change).
                // -----------------------------------------------------------------
                string modifiedJson = JsonSerializer.Serialize(timeline, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText("timeline_modified.json", modifiedJson);
                Console.WriteLine("Modified TimelineInfo serialized to JSON.");

                // -----------------------------------------------------------------
                // 6. Deserialize the original JSON back into a new TimelineInfo object.
                // -----------------------------------------------------------------
                TimelineInfo deserializedTimeline = JsonSerializer.Deserialize<TimelineInfo>(json);

                // -----------------------------------------------------------------
                // 7. (Optional) Use deserialized data – here we just output it.
                // -----------------------------------------------------------------
                Console.WriteLine($"Deserialized TimelineInfo: Name={deserializedTimeline?.Name}, " +
                                  $"Start={deserializedTimeline?.StartDate:d}, End={deserializedTimeline?.EndDate:d}, " +
                                  $"Style={deserializedTimeline?.Style}, Row={deserializedTimeline?.Row}, Column={deserializedTimeline?.Column}");

                // -----------------------------------------------------------------
                // 8. Save the workbook to verify that the PivotTable appears.
                // -----------------------------------------------------------------
                string outputXlsx = "TimelineDemo.xlsx";
                workbook.Save(outputXlsx, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook with PivotTable saved as: {Path.GetFullPath(outputXlsx)}");

                // -----------------------------------------------------------------
                // 9. (Optional) Render the worksheet containing the PivotTable to an image.
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    HorizontalResolution = 150,
                    VerticalResolution = 150,
                    OnePagePerSheet = true
                };

                SheetRender sr = new SheetRender(sheet, imgOptions);
                sr.ToImage(0, "TimelineDemo.png");
                Console.WriteLine("Worksheet rendered to image: TimelineDemo.png");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}