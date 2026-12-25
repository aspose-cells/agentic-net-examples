using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Timelines;

class Program
{
    // Placeholder token that will be replaced in the template
    private const string ProjectNamePlaceholder = "{{ProjectName}}";

    static void Main(string[] args)
    {
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: Program.exe <TemplatePath> <OutputPath> <ProjectName>");
            return;
        }

        string templatePath = args[0];
        string outputPath = args[1];
        string projectName = args[2];

        if (!File.Exists(templatePath))
        {
            Console.WriteLine($"Error: Template file not found at '{templatePath}'.");
            return;
        }

        try
        {
            // Load the custom template workbook
            Workbook workbook = new Workbook(templatePath);
            Console.WriteLine("Template loaded successfully.");

            // Replace placeholder text with the dynamic project name
            ReplacePlaceholderInWorkbook(workbook, ProjectNamePlaceholder, projectName);
            Console.WriteLine($"Placeholder '{ProjectNamePlaceholder}' replaced with '{projectName}'.");

            // Ensure there is a worksheet to work with (use the first one)
            Worksheet sheet = workbook.Worksheets[0];

            // Add sample data required for a timeline (if not already present)
            // For demonstration we add a simple table with dates and values
            AddSampleTimelineData(sheet);

            // Create a pivot table based on the sample data
            PivotTable pivot = CreatePivotTableForTimeline(sheet);

            // Add a timeline control linked to the pivot table's date field
            AddTimelineControl(sheet, pivot, "Date");

            // Save the resulting workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <summary>
    /// Scans all cells in the workbook and replaces occurrences of a placeholder string.
    /// </summary>
    private static void ReplacePlaceholderInWorkbook(Workbook workbook, string placeholder, string replacement)
    {
        foreach (Worksheet ws in workbook.Worksheets)
        {
            Cells cells = ws.Cells;
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    if (cell.Type == CellValueType.IsString && cell.StringValue.Contains(placeholder))
                    {
                        string newValue = cell.StringValue.Replace(placeholder, replacement);
                        cell.PutValue(newValue);
                    }
                }
            }
        }
    }

    /// <summary>
    /// Inserts a small data table that will be used for the pivot table and timeline.
    /// The table contains a Date column and a Value column.
    /// </summary>
    private static void AddSampleTimelineData(Worksheet sheet)
    {
        Cells cells = sheet.Cells;

        // Header
        cells["A1"].PutValue("Date");
        cells["B1"].PutValue("Value");

        // Sample rows
        DateTime start = DateTime.Today.AddMonths(-2);
        Random rnd = new Random();

        for (int i = 0; i < 12; i++)
        {
            cells[$"A{2 + i}"].PutValue(start.AddMonths(i));
            cells[$"B{2 + i}"].PutValue(rnd.Next(100, 500));
        }
    }

    /// <summary>
    /// Creates a pivot table on the worksheet based on the sample data range.
    /// </summary>
    private static PivotTable CreatePivotTableForTimeline(Worksheet sheet)
    {
        // Define the source data range (including headers)
        string sourceRange = "A1:B13"; // 12 rows of data + header

        // Destination for the pivot table
        string destCell = "D3";

        // Add the pivot table
        int pivotIndex = sheet.PivotTables.Add(sourceRange, destCell, "TimelinePivot");
        PivotTable pivot = sheet.PivotTables[pivotIndex];

        // Add the Date field to the row area (required for timeline)
        pivot.AddFieldToArea(PivotFieldType.Row, "Date");

        // Add the Value field to the data area
        pivot.AddFieldToArea(PivotFieldType.Data, "Value");

        // Refresh to calculate
        pivot.RefreshData();
        pivot.CalculateData();

        return pivot;
    }

    /// <summary>
    /// Adds a timeline control linked to the specified pivot table and date field.
    /// </summary>
    private static void AddTimelineControl(Worksheet sheet, PivotTable pivot, string dateFieldName)
    {
        // The Timelines collection is accessed via the Worksheet.Timelines property
        // The Add method signature: Timeline Add(PivotTable pivotTable, int row, int column, string fieldName);
        // We'll place the timeline at the top-left corner (row 0, column 0)
        sheet.Timelines.Add(pivot, 0, 0, dateFieldName);
        Console.WriteLine($"Timeline added for field '{dateFieldName}'.");
    }
}