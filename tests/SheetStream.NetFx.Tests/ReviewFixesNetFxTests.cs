using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using SheetStream;
using SheetStream.Reading;
using Xunit;

namespace SheetStream.NetFx.Tests
{
    /// <summary>
    /// The netstandard2.0 build on .NET Framework, for the fixes whose code differs from the modern build (a different
    /// shared string lookup, a different inline text encoder) or that must hold on both.
    /// </summary>
    public class ReviewFixesNetFxTests
    {
        private sealed class Response : Stream // As the response of ASP.NET: it neither seeks nor tells its position.
        {
            public readonly MemoryStream Sent = new MemoryStream();
            public override bool CanRead => false;
            public override bool CanSeek => false;
            public override bool CanWrite => true;
            public override long Length => throw new NotSupportedException();
            public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
            public override void Flush() { }
            public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
            public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
            public override void SetLength(long value) => throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset, int count) => Sent.Write(buffer, offset, count);
        }

        [Fact]
        public void AnOutputWithoutAPosition_TakesAWorkbook()
        {
            var response = new Response();
            using (var package = new ExcelPackage(response, leaveOpen: true))
            {
                package.Workbook.Worksheets.Add("S").Row().WriteCell("sent");
                package.Save();
            }
            using (var reader = ExcelReader.Open(new MemoryStream(response.Sent.ToArray())))
                Assert.Equal("sent", reader.ReadRows("S").Single()[0]);

            // Filling and editing write to such an output as well.
            foreach (var edit in new[] { false, true })
            {
                var next = new Response();
                var source = new MemoryStream(response.Sent.ToArray());
                using (var package = edit ? ExcelPackage.Edit(source, next, leaveOpen: true) : ExcelPackage.OpenTemplate(source, next, leaveOpen: true))
                {
                    if (edit) package.Workbook.Worksheets.Edit("S").Cells["A2"].Value = "more";
                    else package.Workbook.Worksheets.Open("S").Row(2).WriteCell("more");
                    package.Save();
                }
                using (var reader = ExcelReader.Open(new MemoryStream(next.Sent.ToArray())))
                    Assert.Equal(new[] { "sent", "more" }, reader.ReadRows("S").Select(r => r.GetString(0)));
            }
        }

        [Fact]
        public void Skip_PastTheLastColumn_IsRefused_AndTheRowStaysValid()
        {
            var bytes = ExcelPackage.CreateBytes(wb =>
            {
                var s = wb.Worksheets.Add("S");
                var r = s.Row().WriteCell("a");
                Assert.Throws<ArgumentOutOfRangeException>(() => r.Skip(int.MaxValue));
                Assert.Equal(2, r.NextColumn);
                r.WriteCell("b");
                r.Skip(16382); // To the column after XFD: the row is complete.
                Assert.Throws<InvalidOperationException>(() => r.WriteCell("past the edge"));
                s.Row().WriteCell("next");
            });
            using (var reader = ExcelReader.Open(new MemoryStream(bytes)))
            {
                var rows = reader.ReadRows("S").ToList();
                Assert.Equal(2, rows.Count);
                Assert.Equal("a", rows[0][0]);
                Assert.Equal("b", rows[0][1]);
                Assert.Equal("next", rows[1][0]);
            }
        }

        [Fact]
        public void TextOfMoreThan32767Characters_IsRefused_AndTheWriterStaysUsable()
        {
            var longest = new string('w', 32767);
            var bytes = ExcelPackage.CreateBytes(wb =>
            {
                var s = wb.Worksheets.Add("S");
                var r = s.Row().WriteCell(longest);
                var e = Assert.Throws<ArgumentException>(() => r.WriteCell(new string('w', 32768)));
                Assert.Contains("32,767", e.Message);
                Assert.Throws<ArgumentException>(() => r.WriteInlineString(new string('w', 32768)));
                Assert.Throws<ArgumentException>(() => r.WriteRichText(new RichText(new string('w', 32768))));
                Assert.Equal(2, r.NextColumn);
                r.WriteCell("after");
            });
            using (var reader = ExcelReader.Open(new MemoryStream(bytes)))
            {
                var row = reader.ReadRows("S").Single();
                Assert.Equal(longest, row[0]);
                Assert.Equal("after", row[1]);
            }
        }

        [Fact]
        public void CarriageReturns_AreWrittenAsCharacterReferences_AndReadBackAsCarriageReturns()
        {
            var texts = new[] { "a\r\nb", "a\rb", "\r", " lead\r\ntrail\r\n ", "x & <y>\r\n\"q\"\r_x0041_\t", "é€😀\r\nz" };
            foreach (var storage in new[] { StringStorage.Auto, StringStorage.Shared, StringStorage.Inline })
            {
                var bytes = ExcelPackage.CreateBytes(wb =>
                {
                    var s = wb.Worksheets.Add("S");
                    foreach (var text in texts) s.Row().WriteCell(text).WriteInlineString(text);
                    s.Row().WriteRichText(new RichText("one\r\ntwo") { Bold = true }, new RichText("\rthree"));
                }, new PackageOptions { StringStorage = storage });

                using (var reader = ExcelReader.Open(new MemoryStream(bytes)))
                {
                    var rows = reader.ReadRows("S").ToList();
                    for (var i = 0; i < texts.Length; i++)
                    {
                        Assert.Equal(texts[i], rows[i][0]);
                        Assert.Equal(texts[i], rows[i][1]);
                    }
                    Assert.Equal("one\r\ntwo\rthree", rows[texts.Length][0]);
                }
                using (var zip = new System.IO.Compression.ZipArchive(new MemoryStream(bytes), System.IO.Compression.ZipArchiveMode.Read))
                foreach (var name in new[] { "xl/worksheets/sheet1.xml", "xl/sharedStrings.xml" })
                using (var part = new StreamReader(zip.GetEntry(name).Open()))
                    Assert.DoesNotContain("\r", part.ReadToEnd());
            }
        }

        [Fact]
        public void AUniqueColumnOnASecondSheet_DoesNotGrowTheSharedTable()
        {
            long Unique(int sheets)
            {
                long unique = 0;
                ExcelPackage.CreateBytes(wb =>
                {
                    for (var n = 0; n < sheets; n++)
                    {
                        var s = wb.Worksheets.Add("S" + n);
                        for (var i = 0; i < 20000; i++) s.Row().WriteCell("Order SO-" + i.ToString("D8"));
                    }
                    unique = wb.SharedStrings.UniqueCount;
                });
                return unique;
            }

            Assert.Equal(Unique(1), Unique(2));
        }

        public sealed class Priced
        {
            public decimal Price { get; set; }
        }

        /// <summary>Fixes of 0.7.1 that go through number formatting or the XML writer, which differ on this runtime.</summary>
        [Fact]
        public void DecimalsAndLineBreaksInHeaders_ReadBackAsWritten()
        {
            var bytes = ExcelPackage.CreateBytes(wb =>
            {
                var s = wb.Worksheets.Add("S");
                s.AddTable("T", "A1:B2");
                s.Row().WriteCells("Price", "Two\nlines");
                s.Row().WriteCells(19.99, "x");
            });
            using (var reader = ExcelReader.Open(new MemoryStream(bytes)))
                Assert.Equal("19.99", reader.Read<Priced>("S").Single().Price.ToString(System.Globalization.CultureInfo.InvariantCulture));
            using (var zip = new System.IO.Compression.ZipArchive(new MemoryStream(bytes)))
            using (var table = zip.GetEntry("xl/tables/table1.xml").Open())
                Assert.Contains(System.Xml.Linq.XDocument.Load(table).Descendants(), e => (string)e.Attribute("name") == "Two\nlines");
        }

        [Fact]
        public void AStyleOfAnotherWorkbook_AndOneStreamForBoth_AreRefused()
        {
            SheetStream.Styles.CellStyle foreign = null;
            var bytes = ExcelPackage.CreateBytes(wb =>
            {
                foreign = wb.Styles.Create(o => o.Font.Bold = true);
                wb.Worksheets.Add("S").Row().WriteCell("a", foreign);
            });
            ExcelPackage.CreateBytes(wb =>
            {
                var row = wb.Worksheets.Add("S").Row();
                Assert.Throws<ArgumentException>(() => row.WriteCell("b", foreign));
            });
            var stream = new MemoryStream(bytes);
            Assert.Throws<ArgumentException>(() => ExcelPackage.Edit(stream, stream));
            Assert.True(stream.CanRead);
        }
    }
}
