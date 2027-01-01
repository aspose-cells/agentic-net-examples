// Title: C# example: paginate Aspose.Cells smart marker rows by limiting rows per sheet and generating additional worksheets
// Common Searches: Aspose.Cells C# paginate smart marker output into separate worksheets | limit smart marker rows per worksheet using WorkbookDesigner in .NET | split large data source across multiple sheets with Aspose.Cells smart markers | how to create page worksheets for smart markers in C# Aspose.Cells | Aspose.Cells smart marker pagination with max rows per sheet example | C# generate Excel pages from smart markers with row limit per sheet
// Tags: smart marker row pagination Aspose.Cells | WorkbookDesigner process single worksheet | limit rows per sheet Aspose.Cells | auto generate multiple worksheets from data table | C# Aspose.Cells pagination sample | Excel smart marker chunking

using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerPaginationDemo
{
    // Simple data class used for the demo
    // The sample creates a template workbook containing smart markers, converts a list of Person objects into a DataTable, calculates how many sheets are needed based on a 20‑row limit per sheet, and then iterates through each page. For each page it copies the template sheet, binds only the rows for that page to the "Data" smart marker source, processes that sheet with WorkbookDesigner, and finally removes the original template before saving the paginated workbook as an XLSX file.
    public class Person
    {
        public string Name { get; set; }
        public int Age { get; set; }

        public Person(string name, int age)
        {
            Name = name;
            Age = age;
        }
    }

    class Program
    {
        // Maximum number of data rows that should appear on a single worksheet
        private const int MaxRowsPerSheet = 20;

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a template workbook that contains smart markers.
                // -----------------------------------------------------------------
                Workbook templateWorkbook = new Workbook();
                Worksheet templateSheet = templateWorkbook.Worksheets[0];
                templateSheet.Name = "Template";

                // Header row
                templateSheet.Cells["A1"].PutValue("Name");
                templateSheet.Cells["B1"].PutValue("Age");

                // Smart marker row – this row will be repeated for each data item
                // Note: the data source name is "Data"
                templateSheet.Cells["A2"].PutValue("&=Data.Name");
                templateSheet.Cells["B2"].PutValue("&=Data.Age");

                // -----------------------------------------------------------------
                // 2. Prepare a large data source (e.g., 73 persons) to demonstrate pagination.
                // -----------------------------------------------------------------
                List<Person> allPersons = new List<Person>();
                for (int i = 1; i <= 73; i++)
                {
                    allPersons.Add(new Person($"Person {i}", 20 + (i % 30)));
                }

                // Convert the list to a DataTable – Aspose.Cells works with DataTable as a data source.
                DataTable fullTable = ConvertToDataTable(allPersons, "Data");

                // -----------------------------------------------------------------
                // 3. Determine how many worksheets are required.
                // -----------------------------------------------------------------
                int totalRows = fullTable.Rows.Count;
                int pageCount = (int)Math.Ceiling(totalRows / (double)MaxRowsPerSheet);

                // -----------------------------------------------------------------
                // 4. Create a WorkbookDesigner that will process the smart markers.
                // -----------------------------------------------------------------
                Workbook resultWorkbook = templateWorkbook; // reuse the same workbook
                WorkbookDesigner designer = new WorkbookDesigner(resultWorkbook);

                // Store the original template sheet index (do not rename it)
                int templateIndex = resultWorkbook.Worksheets["Template"].Index;

                // -----------------------------------------------------------------
                // 5. Process each page (chunk) separately.
                // -----------------------------------------------------------------
                for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                {
                    // Determine the range of rows for this page
                    int startRow = pageIndex * MaxRowsPerSheet;
                    int rowsThisPage = Math.Min(MaxRowsPerSheet, totalRows - startRow);

                    // Create a DataTable that contains only the rows for this page
                    DataTable pageTable = fullTable.Clone(); // copies schema only
                    for (int r = startRow; r < startRow + rowsThisPage; r++)
                    {
                        pageTable.ImportRow(fullTable.Rows[r]);
                    }

                    // -----------------------------------------------------------------
                    // 6. Copy the template sheet and name it for the current page.
                    // -----------------------------------------------------------------
                    int targetSheetIndex = resultWorkbook.Worksheets.AddCopy(templateIndex);
                    Worksheet targetSheet = resultWorkbook.Worksheets[targetSheetIndex];
                    targetSheet.Name = $"Page_{pageIndex + 1}";

                    // -----------------------------------------------------------------
                    // 7. Bind the page data source and process only this worksheet.
                    // -----------------------------------------------------------------
                    designer.ClearDataSource();                     // avoid cross‑contamination
                    designer.SetDataSource("Data", pageTable);      // bind current page data
                    designer.Process(targetSheetIndex, true);       // process this sheet only
                }

                // -----------------------------------------------------------------
                // 8. Remove the original template sheet (no longer needed).
                // -----------------------------------------------------------------
                if (resultWorkbook.Worksheets["Template"] != null)
                {
                    resultWorkbook.Worksheets.RemoveAt(resultWorkbook.Worksheets["Template"].Index);
                }

                // -----------------------------------------------------------------
                // 9. Save the resulting workbook.
                // -----------------------------------------------------------------
                string outputPath = "PaginatedSmartMarkers.xlsx";
                resultWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Total pages: {pageCount}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static DataTable ConvertToDataTable<T>(IList<T> data, string tableName)
        {
            DataTable table = new DataTable(tableName);
            if (data == null || data.Count == 0)
                return table;

            // Use reflection to get property info
            var props = typeof(T).GetProperties();
            foreach (var prop in props)
            {
                Type propType = prop.PropertyType;
                // Handle nullable types
                if (propType.IsGenericType && propType.GetGenericTypeDefinition() == typeof(Nullable<>))
                    propType = Nullable.GetUnderlyingType(propType);
                table.Columns.Add(prop.Name, propType);
            }

            // Populate rows
            foreach (var item in data)
            {
                DataRow row = table.NewRow();
                foreach (var prop in props)
                {
                    object value = prop.GetValue(item, null) ?? DBNull.Value;
                    row[prop.Name] = value;
                }
                table.Rows.Add(row);
            }

            return table;
        }
    }
}
