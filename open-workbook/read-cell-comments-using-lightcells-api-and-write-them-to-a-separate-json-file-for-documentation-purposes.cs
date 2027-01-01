using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsLightCellsCommentExport
{
    // Simple DTO for JSON serialization
    public class CommentInfo
    {
        public string SheetName { get; set; } = string.Empty;
        public int SheetIndex { get; set; }
        public int Row { get; set; }
        public int Column { get; set; }
        public string Address { get; set; } = string.Empty;
        public string Note { get; set; } = string.Empty;
        public List<ThreadedCommentInfo> ThreadedComments { get; set; } = new List<ThreadedCommentInfo>();
    }

    public class ThreadedCommentInfo
    {
        public string AuthorName { get; set; } = string.Empty;
        public string AuthorUserId { get; set; } = string.Empty;
        public string AuthorProviderId { get; set; } = string.Empty;
        public DateTime CreatedTime { get; set; }
        public string Notes { get; set; } = string.Empty;
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input Excel file path and output JSON file path.
            // If not supplied, use defaults in the current directory.
            string inputPath = args.Length > 0 ? args[0] : "InputWithComments.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "CommentsExport.json";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (standard loading is sufficient for comment extraction)
                var workbook = new Workbook(inputPath);
                var collectedComments = new List<CommentInfo>();

                // Iterate through all worksheets and their comments
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Comment comment in sheet.Comments)
                    {
                        var info = new CommentInfo
                        {
                            SheetName = sheet.Name,
                            SheetIndex = sheet.Index,
                            Row = comment.Row,
                            Column = comment.Column,
                            // Use cell address derived from row/column
                            Address = sheet.Cells[comment.Row, comment.Column].Name,
                            Note = comment.Note ?? string.Empty
                        };

                        // Gather threaded comments if any
                        if (comment.ThreadedComments != null && comment.ThreadedComments.Count > 0)
                        {
                            foreach (ThreadedComment tc in comment.ThreadedComments)
                            {
                                var tcInfo = new ThreadedCommentInfo
                                {
                                    AuthorName = tc.Author?.Name ?? string.Empty,
                                    AuthorUserId = tc.Author?.UserId ?? string.Empty,
                                    AuthorProviderId = tc.Author?.ProviderId ?? string.Empty,
                                    CreatedTime = tc.CreatedTime,
                                    Notes = tc.Notes ?? string.Empty
                                };
                                info.ThreadedComments.Add(tcInfo);
                            }
                        }

                        collectedComments.Add(info);
                    }
                }

                // Serialize to JSON with indentation for readability.
                var jsonOptions = new JsonSerializerOptions { WriteIndented = true };
                string json = JsonSerializer.Serialize(collectedComments, jsonOptions);

                // Write JSON to file.
                File.WriteAllText(outputPath, json);
                Console.WriteLine($"Successfully exported {collectedComments.Count} comment(s) to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}