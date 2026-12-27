using System;
using System.Xml;

namespace SheetStream.Internal
{
    /// <summary>
    /// Streams XML from a reader to a writer node by node, so template parts are copied without being
    /// loaded into a DOM. Callers can rewrite attribute values and drop whole elements on the way.
    /// </summary>
    internal static class XmlCopy
    {
        /// <summary>
        /// Settings for reading untrusted template parts: no DTDs, no external resolution. Comments and
        /// processing instructions are ignored, which makes the parser skip their content instead of buffering
        /// it; Excel writes neither into a workbook part, and <see cref="GuardedPartReader"/> relies on it.
        /// </summary>
        /// <remarks>A new instance per reader, because each needs a name table of its own (<see cref="BoundedNameTable"/>).</remarks>
        public static XmlReaderSettings ReaderSettings() => new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            IgnoreComments = true,
            IgnoreProcessingInstructions = true,
            NameTable = new BoundedNameTable(),
            CloseInput = true,
        };

        /// <summary>
        /// Rewrites one attribute value. Receives the element's local name, the attribute's local name and the
        /// current value, and returns the value to write, or null to drop the attribute.
        /// </summary>
        public delegate string? AttributeRewriter(string element, string attribute, string value);

        /// <summary>
        /// Writes the start tag of the element the reader is on, copying (and optionally rewriting) its
        /// attributes. Leaves the reader on the start tag. Returns true when the element was empty, in which
        /// case the end tag has already been written.
        /// </summary>
        public static bool CopyStartElement(XmlReader r, XmlWriter w, AttributeRewriter? rewrite = null)
        {
            var element = r.LocalName;
            var empty = r.IsEmptyElement;
            w.WriteStartElement(r.Prefix, r.LocalName, r.NamespaceURI);
            if (r.MoveToFirstAttribute())
            {
                do
                {
                    var value = r.Value;
                    // Namespace declarations are copied verbatim; rewriting applies to ordinary attributes only.
                    if (rewrite != null && r.Prefix != "xmlns" && r.LocalName != "xmlns")
                    {
                        var replaced = rewrite(element, r.LocalName, value);
                        if (replaced == null) continue;
                        value = replaced;
                    }
                    w.WriteAttributeString(r.Prefix, r.LocalName, r.NamespaceURI, value);
                }
                while (r.MoveToNextAttribute());
                r.MoveToElement();
            }
            if (empty) w.WriteEndElement();
            return empty;
        }

        /// <summary>
        /// Copies the current node and its whole subtree, rewriting attributes as it goes, and leaves the reader
        /// on the node after it. Elements for which <paramref name="drop"/> returns true are skipped entirely, and the
        /// text of formulas passes through <paramref name="formula"/>. The cells of a validation or conditional format that is kept in an
        /// extension list, where they are text and not an attribute, pass through <paramref name="sqref"/>.
        /// </summary>
        public static void CopySubtree(XmlReader r, XmlWriter w, AttributeRewriter? rewrite = null, Func<XmlReader, bool>? drop = null, Func<string, string>? formula = null, Func<string, string>? sqref = null)
        {
            if (r.NodeType != XmlNodeType.Element)
            {
                CopyNode(r, w);
                r.Read();
                return;
            }

            // Iterative on purpose: a crafted template with thousands of nested elements would overflow the
            // stack of a recursive copy, and a StackOverflowException kills the process with no chance to catch it.
            var rootDepth = r.Depth;
            var inFormula = false;
            var inRule = false;  // Inside the last rule or sparkline that was opened it is a rule.
            var inCells = false;
            var open = 0; // Elements started and not yet ended, relative to the subtree root.
            do
            {
                switch (r.NodeType)
                {
                    case XmlNodeType.Element:
                        if (r.Depth - rootDepth > MaxDepth)
                            throw new System.IO.InvalidDataException($"The workbook nests XML deeper than {MaxDepth} levels, which no Excel file does. It is damaged or crafted.");
                        if (drop != null && drop(r))
                        {
                            r.Skip(); // Moves past the dropped element.
                            if (open == 0) return;
                            continue;
                        }
                        if (CopyStartElement(r, w, rewrite))
                        {
                            r.Read();
                            if (open == 0) return; // An empty root element: done.
                            continue;
                        }
                        open++;
                        inFormula = formula != null && HoldsFormula(r.LocalName);
                        if (sqref != null)
                        {
                            inCells = inRule && r.LocalName == "sqref";
                            if (r.LocalName == "dataValidation" || r.LocalName == "conditionalFormatting") inRule = true;
                            else if (r.LocalName == "sparkline") inRule = false;
                        }
                        r.Read();
                        continue;
                    case XmlNodeType.EndElement:
                        w.WriteFullEndElement();
                        open--;
                        inFormula = false;
                        inCells = false;
                        r.Read();
                        if (open == 0) return;
                        continue;
                    default:
                        if (inFormula && r.NodeType == XmlNodeType.Text) XmlTextUtil.WriteText(w, formula!(r.Value));
                        else if (inCells && r.NodeType == XmlNodeType.Text) XmlTextUtil.WriteText(w, sqref!(r.Value));
                        else CopyNode(r, w);
                        r.Read();
                        continue;
                }
            }
            while (!r.EOF);
        }

        /// <summary>True for the elements of sheets, tables and the workbook part whose text is a formula that can use a table.</summary>
        public static bool HoldsFormula(string element)
            => element == "f" || element == "definedName" || element == "calculatedColumnFormula" || element == "totalsRowFormula";

        /// <summary>
        /// Deepest nesting accepted below a copied element. Real SpreadsheetML parts nest about a dozen levels
        /// (DrawingML in extension lists a little more); anything far beyond that is a malformed or hostile file.
        /// </summary>
        public const int MaxDepth = 256;

        /// <summary>Copies a single non-element node (text, whitespace, comment, processing instruction).</summary>
        public static void CopyNode(XmlReader r, XmlWriter w)
        {
            switch (r.NodeType)
            {
                case XmlNodeType.Text: XmlTextUtil.WriteText(w, r.Value); break; // A CR the parser was given as &#xD; must not become a raw one.
                case XmlNodeType.CDATA: w.WriteCData(r.Value); break;
                case XmlNodeType.Whitespace:
                case XmlNodeType.SignificantWhitespace:
                    // A text made only of white space (&#xD;, " &#xD;&#xA; ") is reported as a whitespace node, and WriteWhitespace
                    // writes a CR raw, which is read back as LF. Written as text it keeps its CRs.
                    if (r.Value.IndexOf('\r') >= 0) XmlTextUtil.WriteText(w, r.Value);
                    else w.WriteWhitespace(r.Value);
                    break;
                case XmlNodeType.Comment: w.WriteComment(r.Value); break;
                case XmlNodeType.ProcessingInstruction: w.WriteProcessingInstruction(r.Name, r.Value); break;
                case XmlNodeType.EndElement: w.WriteFullEndElement(); break;
                // XmlDeclaration and DocumentType are handled by the caller (WriteStartDocument) or refused.
            }
        }

        /// <summary>Moves the reader to the document's root element.</summary>
        public static void MoveToRoot(XmlReader r)
        {
            while (r.Read())
                if (r.NodeType == XmlNodeType.Element) return;
            throw new System.IO.InvalidDataException("A part of the workbook has no root element.");
        }
    }
}
