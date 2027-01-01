// Title: Create an Excel attendance matrix with C# using Aspose.Cells indexed smart markers
// Common Searches: C# Aspose.Cells example for filling an Excel table with indexed smart markers from a DataTable | How to generate an attendance report in Excel using WorkbookDesigner and smart marker index syntax | Populate dynamic rows in an Excel worksheet with Aspose.Cells smart markers and a DataTable source | Using Aspose.Cells smart marker collection to create a matrix of employee attendance in C# | Step‑by‑step guide to bind a DataTable to WorkbookDesigner and process indexed smart markers
// Tags: Aspose.Cells indexed smart markers | WorkbookDesigner DataTable binding | Excel attendance matrix generation | C# dynamic row population with smart markers | smart marker index syntax Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerAttendanceDemo
{
    // The sample builds a DataTable of employee attendance, creates an Excel template with indexed smart markers for each row, binds the table to a WorkbookDesigner, processes the markers to fill the matrix, and saves the result as AttendanceReport.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare attendance data (DataTable) – this will be the source
                // ------------------------------------------------------------
                DataTable attendanceTable = CreateAttendanceDataTable();

                // ------------------------------------------------------------
                // 2. Build a template workbook with smart markers using index syntax
                // ------------------------------------------------------------
                Workbook templateWorkbook = BuildTemplateWorkbook(attendanceTable.Rows.Count);

                // ------------------------------------------------------------
                // 3. Bind the data source to the WorkbookDesigner
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);
                // The table name is used as the smart‑marker collection name
                attendanceTable.TableName = "Attendance";
                designer.SetDataSource(attendanceTable);

                // ------------------------------------------------------------
                // 4. Process the smart markers – the matrix will be filled
                // ------------------------------------------------------------
                designer.Process();

                // ------------------------------------------------------------
                // 5. Save the result
                // ------------------------------------------------------------
                string outputPath = "AttendanceReport.xlsx";
                templateWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Attendance report generated successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                // Do not hide failures – report the full exception
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }

        private static DataTable CreateAttendanceDataTable()
        {
            DataTable dt = new DataTable();

            dt.Columns.Add("Employee", typeof(string));
            dt.Columns.Add("Day1", typeof(string));
            dt.Columns.Add("Day2", typeof(string));
            dt.Columns.Add("Day3", typeof(string));

            // Sample data – you can replace this with real data source
            dt.Rows.Add("Alice", "Present", "Absent", "Present");
            dt.Rows.Add("Bob", "Present", "Present", "Present");
            dt.Rows.Add("Charlie", "Absent", "Present", "Absent");
            dt.Rows.Add("Diana", "Present", "Present", "Present");

            return dt;
        }

        /// <summary>
        /// Builds a workbook that contains a header row and a set of rows
        /// with smart markers using index syntax (Attendance[0], Attendance[1], …).
        /// The number of rows generated equals <paramref name="rowCount"/>.
        /// </summary>
        private static Workbook BuildTemplateWorkbook(int rowCount)
        {
            // Create a new empty workbook
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Attendance";

            Cells cells = ws.Cells;

            // Header row (row 0)
            cells["A1"].PutValue("Employee");
            cells["B1"].PutValue("Day 1");
            cells["C1"].PutValue("Day 2");
            cells["D1"].PutValue("Day 3");

            // Starting from row 2 (index 1) we will place smart markers.
            // Use index syntax so each row refers to a specific record.
            for (int i = 0; i < rowCount; i++)
            {
                int excelRow = i + 2; // Excel rows are 1‑based; row 2 is the first data row

                // Smart marker strings with index i
                string employeeMarker = $"&=[Attendance[{i}].Employee]";
                string day1Marker = $"&=[Attendance[{i}].Day1]";
                string day2Marker = $"&=[Attendance[{i}].Day2]";
                string day3Marker = $"&=[Attendance[{i}].Day3]";

                // Place the markers into the cells
                cells[$"A{excelRow}"].PutValue(employeeMarker);
                cells[$"B{excelRow}"].PutValue(day1Marker);
                cells[$"C{excelRow}"].PutValue(day2Marker);
                cells[$"D{excelRow}"].PutValue(day3Marker);
            }

            // Optional: apply a simple style for readability
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            StyleFlag flag = new StyleFlag { Font = true, CellShading = true };
            cells.CreateRange("A1:D1").ApplyStyle(headerStyle, flag);

            return wb;
        }
    }
}
