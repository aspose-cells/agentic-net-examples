using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AxisLabelExtractor
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Input and output file paths
                string inputPath = "input.xlsx";
                string outputPath = "output.xlsx";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                Workbook workbook;

                // Load existing workbook or create a sample one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                    Console.WriteLine("Created a sample workbook with data and a chart.");
                }

                // Assume the first worksheet contains the chart
                Worksheet dataSheet = workbook.Worksheets[0];
                Chart chart = FindFirstChart(dataSheet);
                if (chart == null)
                {
                    Console.WriteLine("No chart found in the first worksheet. Exiting.");
                    return;
                }

                // Retrieve the category (axis) range from the chart's series collection
                string categoryRange = chart.NSeries.CategoryData;
                if (string.IsNullOrEmpty(categoryRange))
                {
                    Console.WriteLine("The chart does not have CategoryData defined. Exiting.");
                    return;
                }

                // Get the range object that holds the labels
                Aspose.Cells.Range labelRange = dataSheet.Cells.CreateRange(categoryRange);
                int rowCount = labelRange.RowCount;

                // Get or create a worksheet to store the extracted labels
                Worksheet labelSheet = GetOrCreateWorksheet(workbook, "AxisLabels");

                // Copy each label into column A of the label sheet
                for (int i = 0; i < rowCount; i++)
                {
                    string label = labelRange[i, 0].StringValue;
                    labelSheet.Cells[i, 0].PutValue(label);
                }

                Console.WriteLine($"Extracted {rowCount} axis label(s) and stored them in worksheet \"{labelSheet.Name}\" column A.");

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Finds the first chart in the given worksheet.
        /// </summary>
        private static Chart FindFirstChart(Worksheet sheet)
        {
            return sheet.Charts.Count > 0 ? sheet.Charts[0] : null;
        }

        /// <summary>
        /// Retrieves an existing worksheet by name or creates a new one if it does not exist.
        /// </summary>
        private static Worksheet GetOrCreateWorksheet(Workbook wb, string sheetName)
        {
            foreach (Worksheet ws in wb.Worksheets)
            {
                if (ws.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase))
                    return ws;
            }

            int index = wb.Worksheets.Add();
            Worksheet newSheet = wb.Worksheets[index];
            newSheet.Name = sheetName;
            return newSheet;
        }

        /// <summary>
        /// Creates a sample workbook with data and a simple column chart.
        /// This method is used when no input file is provided.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Data";

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("Jan");
            ws.Cells["A3"].PutValue("Feb");
            ws.Cells["A4"].PutValue("Mar");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["B3"].PutValue(150);
            ws.Cells["B4"].PutValue(180);

            // Add a column chart
            int chartIndex = ws.Charts.Add(ChartType.Column, 6, 0, 20, 8);
            Chart chart = ws.Charts[chartIndex];
            chart.Title.Text = "Monthly Sales";

            // Set the data source for the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            return wb;
        }
    }
}