using System;
using System.Globalization;
using System.Text;
using System.Xml;
using SheetStream.Internal;

namespace SheetStream
{
    /// <summary>Printed page orientation.</summary>
    public enum PageOrientation
    {
        /// <summary>Taller than wide.</summary>
        Portrait,
        /// <summary>Wider than tall.</summary>
        Landscape,
    }

    /// <summary>Common paper sizes; values are the ECMA-376 paper size codes.</summary>
    public enum PaperSize
    {
        /// <summary>US Letter, 8.5 x 11 in.</summary>
        Letter = 1,
        /// <summary>US Legal, 8.5 x 14 in.</summary>
        Legal = 5,
        /// <summary>A3, 297 x 420 mm.</summary>
        A3 = 8,
        /// <summary>A4, 210 x 297 mm.</summary>
        A4 = 9,
        /// <summary>A5, 148 x 210 mm.</summary>
        A5 = 11,
        /// <summary>US Tabloid, 11 x 17 in.</summary>
        Tabloid = 3,
    }

    /// <summary>
    /// Print settings of a worksheet. Everything here can be set any time before the sheet is sealed, except
    /// <see cref="FitToWidth"/> and <see cref="FitToHeight"/>, which Excel stores in the sheet header and so
    /// must be set before the first row is written. Values are checked when they are set. On a sheet that is edited or fills a
    /// template, every setting throws <see cref="NotSupportedException"/>: the sheet keeps the ones it has.
    /// </summary>
    public sealed class PageSetup
    {
        private readonly Worksheet _sheet;
        private int? _fitToWidth;
        private int? _fitToHeight;
        private int? _scale;
        private (double Left, double Right, double Top, double Bottom, double Header, double Footer)? _margins;
        private string? _header;
        private string? _footer;
        private (int From, int To)? _printTitleRows;
        private (int From, int To)? _printTitleColumns;
        private string? _printArea;

        internal PageSetup(Worksheet sheet)
        {
            _sheet = sheet;
        }

        private PageOrientation? _orientation;

        /// <summary>Page orientation; null keeps the printer default.</summary>
        public PageOrientation? Orientation
        {
            get => _orientation;
            set { _sheet.EnsureCanAdd("Page setup"); _orientation = value; }
        }

        private PaperSize? _paperSize;

        /// <summary>Paper size; null keeps the printer default.</summary>
        public PaperSize? PaperSize
        {
            get => _paperSize;
            set { _sheet.EnsureCanAdd("Page setup"); _paperSize = value; }
        }

        /// <summary>Print scale in percent (10 to 400). Ignored when fit-to-page is used.</summary>
        public int? Scale
        {
            get => _scale;
            set
            {
                _sheet.EnsureCanAdd("Page setup");
                if (value.HasValue && (value < 10 || value > 400)) throw new ArgumentOutOfRangeException(nameof(Scale), value, "Print scale must be between 10 and 400 percent.");
                _scale = value;
            }
        }

        /// <summary>
        /// Fit the printout to this many pages wide (0 = automatic). Must be set before the first row,
        /// because the "fit to page" switch lives in the sheet header.
        /// </summary>
        public int? FitToWidth
        {
            get => _fitToWidth;
            set { _sheet.EnsureHeaderNotWritten("Fit-to-page printing"); _fitToWidth = Pages(value, nameof(FitToWidth)); }
        }

        /// <summary>Fit the printout to this many pages tall (0 = automatic). Must be set before the first row.</summary>
        public int? FitToHeight
        {
            get => _fitToHeight;
            set { _sheet.EnsureHeaderNotWritten("Fit-to-page printing"); _fitToHeight = Pages(value, nameof(FitToHeight)); }
        }

        private bool _printGridlines;

        /// <summary>Print the cell gridlines.</summary>
        public bool PrintGridlines
        {
            get => _printGridlines;
            set { _sheet.EnsureCanAdd("Page setup"); _printGridlines = value; }
        }

        private bool _centerHorizontally;

        /// <summary>Center the printout horizontally on the page.</summary>
        public bool CenterHorizontally
        {
            get => _centerHorizontally;
            set { _sheet.EnsureCanAdd("Page setup"); _centerHorizontally = value; }
        }

        private bool _centerVertically;

        /// <summary>Center the printout vertically on the page.</summary>
        public bool CenterVertically
        {
            get => _centerVertically;
            set { _sheet.EnsureCanAdd("Page setup"); _centerVertically = value; }
        }

        /// <summary>Margins in inches: left, right, top, bottom, header, footer. Null keeps Excel's defaults.</summary>
        public (double Left, double Right, double Top, double Bottom, double Header, double Footer)? Margins
        {
            get => _margins;
            set
            {
                _sheet.EnsureCanAdd("Page setup");
                if (value is var (left, right, top, bottom, header, footer))
                    foreach (var margin in new[] { left, right, top, bottom, header, footer })
                        if (!(margin >= 0) || double.IsInfinity(margin)) throw new ArgumentOutOfRangeException(nameof(Margins), margin, "A margin is a number of inches, zero or more.");
                _margins = value;
            }
        }

        /// <summary>
        /// Page header. Use Excel's codes: <c>&amp;L</c>, <c>&amp;C</c>, <c>&amp;R</c> for sections,
        /// <c>&amp;P</c> page, <c>&amp;N</c> pages, <c>&amp;D</c> date, <c>&amp;A</c> sheet name. A text
        /// without section codes is centered. An ampersand that is to be printed is written twice, as in
        /// <c>"R&amp;&amp;D"</c>; <see cref="EscapeText"/> does that for text that comes from data. Excel allows 255 characters.
        /// </summary>
        public string? Header
        {
            get => _header;
            set { _sheet.EnsureCanAdd("Page setup"); _header = Checked(value, nameof(Header)); }
        }

        /// <summary>Page footer, same codes as <see cref="Header"/>. Example: <c>"Page &amp;P of &amp;N"</c>.</summary>
        public string? Footer
        {
            get => _footer;
            set { _sheet.EnsureCanAdd("Page setup"); _footer = Checked(value, nameof(Footer)); }
        }

        /// <summary>Doubles the ampersands of a text, so that <see cref="Header"/> and <see cref="Footer"/> print it as it is.</summary>
        /// <example><code>sheet.PageSetup.Header = "&amp;L" + PageSetup.EscapeText(customer.Name) + "&amp;RPage &amp;P";</code></example>
        public static string EscapeText(string text)
        {
            if (text == null) throw new ArgumentNullException(nameof(text));
            return text.Replace("&", "&&");
        }

        /// <summary>Rows repeated at the top of every printed page, e.g. (1, 1) for a header row.</summary>
        public (int From, int To)? PrintTitleRows
        {
            get => _printTitleRows;
            set { _sheet.EnsureNotTemplate("Print titles"); _printTitleRows = Band(value, CellReference.MaxRows, nameof(PrintTitleRows)); }
        }

        /// <summary>Columns repeated at the left of every printed page.</summary>
        public (int From, int To)? PrintTitleColumns
        {
            get => _printTitleColumns;
            set { _sheet.EnsureNotTemplate("Print titles"); _printTitleColumns = Band(value, CellReference.MaxColumns, nameof(PrintTitleColumns)); }
        }

        /// <summary>Restricts printing to a range such as <c>"A1:F50"</c>.</summary>
        public string? PrintArea
        {
            get => _printArea;
            set
            {
                _sheet.EnsureNotTemplate("A print area");
                if (value != null) RangeReference.QualifyAbsolute(value, _sheet.Name); // Throws when it is no range.
                _printArea = value;
            }
        }

        private static int? Pages(int? value, string property)
            => value is int pages && (pages < 0 || pages > 32767) ? throw new ArgumentOutOfRangeException(property, value, "The number of pages must be between 0 (automatic) and 32,767.") : value;

        private static (int From, int To)? Band((int From, int To)? value, int max, string property)
            => value is (int from, int to) && (from < 1 || to < from || to > max) ? throw new ArgumentOutOfRangeException(property, value, $"The first and last must satisfy 1 <= From <= To <= {max}.") : value;

        private static string? Checked(string? text, string property)
        {
            // What counts is the stored text, which has "&C" in front when no section is given.
            if (text != null && Section(text).Length > 255)
                throw new ArgumentException($"The text has {Section(text).Length} characters, codes included. Excel cannot open a workbook with more than 255 in a header or footer.", property);
            return text;
        }

        internal bool FitToPage => _fitToWidth.HasValue || _fitToHeight.HasValue;

        /// <summary>Value of the <c>_xlnm.Print_Titles</c> defined name, or null.</summary>
        internal string? PrintTitlesFormula
        {
            get
            {
                if (PrintTitleRows == null && PrintTitleColumns == null) return null;
                var sheet = RangeReference.QuoteSheetName(_sheet.Name);
                var sb = new StringBuilder();
                if (PrintTitleColumns is (int cf, int ct))
                    sb.Append(sheet).Append("!$").Append(CellReference.ColumnLetters(cf)).Append(":$").Append(CellReference.ColumnLetters(ct));
                if (PrintTitleRows is (int rf, int rt))
                {
                    if (sb.Length > 0) sb.Append(',');
                    sb.Append(sheet).Append("!$").Append(rf.ToString(CultureInfo.InvariantCulture)).Append(":$").Append(rt.ToString(CultureInfo.InvariantCulture));
                }
                return sb.ToString();
            }
        }

        /// <summary>Value of the <c>_xlnm.Print_Area</c> defined name, or null.</summary>
        internal string? PrintAreaFormula => PrintArea == null ? null : RangeReference.QualifyAbsolute(PrintArea, _sheet.Name);

        /// <summary>Writes printOptions, pageMargins, pageSetup and headerFooter, in that schema order.</summary>
        internal void WriteTo(XmlWriter w)
        {
            if (PrintGridlines || CenterHorizontally || CenterVertically)
            {
                w.WriteStartElement("printOptions");
                if (CenterHorizontally) w.WriteAttributeString("horizontalCentered", "1");
                if (CenterVertically) w.WriteAttributeString("verticalCentered", "1");
                if (PrintGridlines) w.WriteAttributeString("gridLines", "1");
                w.WriteEndElement();
            }

            // pageMargins is required whenever pageSetup is present; Excel's defaults are used if unset.
            var hasSetup = Orientation.HasValue || PaperSize.HasValue || Scale.HasValue || FitToPage;
            if (Margins.HasValue || hasSetup || Header != null || Footer != null)
            {
                var m = Margins ?? (0.7, 0.7, 0.75, 0.75, 0.3, 0.3);
                w.WriteStartElement("pageMargins");
                w.WriteAttributeString("left", m.Left.ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("right", m.Right.ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("top", m.Top.ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("bottom", m.Bottom.ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("header", m.Header.ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("footer", m.Footer.ToString(CultureInfo.InvariantCulture));
                w.WriteEndElement();
            }

            if (hasSetup)
            {
                w.WriteStartElement("pageSetup");
                if (PaperSize.HasValue) w.WriteAttributeString("paperSize", ((int)PaperSize.Value).ToString(CultureInfo.InvariantCulture));
                if (Scale.HasValue) w.WriteAttributeString("scale", Scale.Value.ToString(CultureInfo.InvariantCulture));
                if (FitToPage)
                {
                    w.WriteAttributeString("fitToWidth", (_fitToWidth ?? 1).ToString(CultureInfo.InvariantCulture));
                    w.WriteAttributeString("fitToHeight", (_fitToHeight ?? 0).ToString(CultureInfo.InvariantCulture));
                }
                if (Orientation.HasValue) w.WriteAttributeString("orientation", Orientation == PageOrientation.Landscape ? "landscape" : "portrait");
                w.WriteEndElement();
            }

            if (Header != null || Footer != null)
            {
                w.WriteStartElement("headerFooter");
                if (Header != null) w.WriteElementString("oddHeader", Section(Header));
                if (Footer != null) w.WriteElementString("oddFooter", Section(Footer));
                w.WriteEndElement();
            }
        }

        /// <summary>Text without an explicit section code is centred, as in Excel's header dialog.</summary>
        private static string Section(string text)
        {
            var t = XmlTextUtil.Sanitize(text);
            for (var i = 0; i + 1 < t.Length; i++)
            {
                if (t[i] != '&') continue;
                i++; // The code after the ampersand; a second ampersand is a printed one.
                if (t[i] == 'L' || t[i] == 'C' || t[i] == 'R') return t;
            }
            return "&C" + t;
        }
    }
}
