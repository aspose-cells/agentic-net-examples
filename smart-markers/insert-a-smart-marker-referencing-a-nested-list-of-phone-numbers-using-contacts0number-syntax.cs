// Title: Insert a smart marker that references the first phone number in a contacts list using contacts[0].number with Aspose.Cells for .NET (C#)
// Common Searches: how to reference the first item of a DataTable in an Aspose.Cells smart marker C# | using contacts[0].number syntax in Aspose.Cells workbook designer | bind a DataSet containing a contacts table to smart markers in Aspose.Cells | populate Excel cell with phone number from nested list via smart marker | Aspose.Cells example for inserting smart marker that accesses list element
// Tags: smart marker first list element reference | Aspose.Cells WorkbookDesigner dataset binding | C# insert smart marker into Excel cell | Excel generation from contacts DataTable Aspose.Cells | smart marker phone number column

using System;
using System.Data;
using Aspose.Cells;

// The example creates a workbook, places a smart marker "&=\"contacts[0].number\"" in cell A1 to pull the first phone number from a contacts DataTable, binds a DataSet containing the contacts table to the workbook using WorkbookDesigner, processes the marker to replace it with actual data, and saves the result as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and add a worksheet that will hold the smart marker.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Template";

            // 2. Insert the smart marker that references the first contact's phone number.
            //    The syntax contacts[0].number accesses the first element of the contacts collection.
            //    Smart markers are enclosed in &="...".
            sheet.Cells["A1"].PutValue("&=\"contacts[0].number\"");

            // 3. Prepare the data source.
            //    We'll use a DataSet containing a DataTable named "contacts" with a column "number".
            DataSet ds = new DataSet();

            DataTable contactsTable = new DataTable("contacts");
            contactsTable.Columns.Add("number", typeof(string));

            // Populate the table with a few phone numbers.
            contactsTable.Rows.Add("555-0100");
            contactsTable.Rows.Add("555-0111");
            contactsTable.Rows.Add("555-0122");

            ds.Tables.Add(contactsTable);

            // 4. Bind the data source to the workbook using WorkbookDesigner.
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            designer.SetDataSource(ds);

            // 5. Process the smart markers – they will be replaced with actual data.
            designer.Process();

            // 6. Save the result.
            string outputPath = "SmartMarker_NestedList_Output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
