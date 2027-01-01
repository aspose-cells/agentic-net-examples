using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsNamedRangeColumnZ
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate sample data in column Z and categories in column A
                cells["A1"].PutValue("Category");
                cells["Z1"].PutValue("Value");
                string[] categories = { "Jan", "Feb", "Mar", "Apr", "May" };
                double[] values = { 120, 150, 180, 130, 170 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 2, 0].PutValue(categories[i]);   // Column A (Category)
                    cells[i + 2, 25].PutValue(values[i]);    // Column Z (Value)
                }

                // Create a named range that refers to the entire column Z of Sheet1
                int nameIndex = workbook.Worksheets.Names.Add("ColumnZ");
                Name columnZName = workbook.Worksheets.Names[nameIndex];
                columnZName.RefersTo = "=Sheet1!$Z:$Z";

                // Add a column chart that uses the named range as its data source
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Use the named range for the series values
                chart.NSeries.Add("=ColumnZ", true);

                // Optional: set a title for the chart
                chart.Title.Text = "Dynamic Data from Column Z";

                // Save the workbook
                string outputPath = "NamedRangeColumnZChart.xlsx";

                // Ensure the directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Named range 'ColumnZ' refers to the entire column Z and is used as the chart data source.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}