// Title: Load an Excel workbook and compute sum and average of numeric and date cells using Aspose.Cells for .NET
// Common Searches: how to calculate sum and average of numeric cells in an Excel file with Aspose.Cells C# | iterate through all worksheets and process only numeric or date cells using Aspose.Cells .NET | load Excel workbook with LoadOptions and filter numeric values for statistical analysis Aspose.Cells | C# example to read only numeric and date cells from a template.xlsx with Aspose.Cells | using Aspose.Cells to compute statistics on numeric/date cells after opening a workbook
// Tags: load workbook with LoadOptions Aspose.Cells | iterate worksheets numeric date cells C# | compute sum and average of Excel cells Aspose.Cells | filter numeric cells during analysis Aspose.Cells | save processed workbook Aspose.Cells example

using System;
using System.IO;
using Aspose.Cells;

namespace FilterDataKindDemo
{
    // The C# program verifies the presence of a template.xlsx file, loads it using LoadOptions for the XLSX format, iterates through every worksheet and cell, processes only cells whose type is numeric (including dates), accumulates their values to calculate total sum and average, outputs the statistical results, and optionally saves the workbook as filtered_output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the template workbook (replace with your actual file)
            string templatePath = "template.xlsx";

            // Verify that the template file exists
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Error: Template file \"{templatePath}\" not found.");
                return;
            }

            try
            {
                // Configure LoadOptions (LoadDataFilter is not available in older versions)
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // Load the workbook using the configured LoadOptions
                Workbook workbook = new Workbook(templatePath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");

                // Perform statistical analysis on numeric/date cells
                double sum = 0.0;
                int count = 0;

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only numeric (including date) cells
                            if (cell.Type == CellValueType.IsNumeric)
                            {
                                double value = cell.DoubleValue;
                                sum += value;
                                count++;
                            }
                        }
                    }
                }

                if (count == 0)
                {
                    Console.WriteLine("No numeric or date cells were found.");
                }
                else
                {
                    double average = sum / count;
                    Console.WriteLine("Statistical Analysis Results:");
                    Console.WriteLine($"  Total numeric/date cells processed: {count}");
                    Console.WriteLine($"  Sum of values: {sum}");
                    Console.WriteLine($"  Average value: {average}");
                }

                // Optionally, save the workbook
                string outputPath = "filtered_output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
