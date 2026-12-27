using SheetStream;
using SheetStream.Reading;

// Writes and reads through a generated mapper, a template and an edit, and says so when something is not as it was.
var orders = Enumerable.Range(1, 1000).Select(i => new Order { Id = i, Customer = "Customer " + i % 7, Total = i * 1.25m, Placed = new DateTime(2026, 1, 1).AddHours(i), State = (State)(i % 3) }).ToList();
var file = ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("Orders").LoadFromCollection(orders, new LoadOptions { TableName = "Orders" }));

var edited = new MemoryStream();
using (var package = ExcelPackage.Edit(new MemoryStream(file), edited))
{
    package.Workbook.Worksheets.Edit("Orders").Cells["B2"].Value = "Changed";
    package.Save();
}

using var reader = ExcelReader.Open(new MemoryStream(edited.ToArray()));
var back = reader.Read<Order>("Orders").ToList();
orders[0] = orders[0] with { Customer = "Changed" };
if (!orders.SequenceEqual(back)) { Console.Error.WriteLine("What was read is not what was written."); return 1; }
Console.WriteLine($"{back.Count} orders written, edited and read.");
return 0;

public enum State { Open, Paid, Closed }

[SheetRow]
public partial record Order
{
    public int Id { get; init; }
    public string Customer { get; init; } = "";
    public decimal Total { get; init; }
    public DateTime Placed { get; init; }
    public State State { get; init; }
}
