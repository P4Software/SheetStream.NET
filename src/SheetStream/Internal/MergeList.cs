using System.Collections.Generic;

namespace SheetStream.Internal
{
    /// <summary>
    /// The merged ranges of a sheet, in the order they were added, with a way to find one that shares a cell with a given
    /// range. Reports merge a few cells on every row, so comparing each new range with all others would take minutes on
    /// a sheet with a hundred thousand of them.
    /// </summary>
    internal sealed class MergeList
    {
        private const int BlockShift = 6;       // Rows are looked up in blocks of 64.
        private const int MaxBlocksPerMerge = 16;

        private readonly List<RangeReference> _ranges = new List<RangeReference>();
        private readonly List<RangeReference> _tall = new List<RangeReference>(); // Over too many blocks to list in each; few in practice.
        private readonly Dictionary<int, List<RangeReference>> _blocks = new Dictionary<int, List<RangeReference>>();

        public int Count => _ranges.Count;

        public IReadOnlyList<RangeReference> Ranges => _ranges;

        public void Add(RangeReference range)
        {
            _ranges.Add(range);
            var first = range.FromRow >> BlockShift;
            var last = range.ToRow >> BlockShift;
            if (last - first >= MaxBlocksPerMerge)
            {
                _tall.Add(range);
                return;
            }
            for (var block = first; block <= last; block++)
            {
                if (!_blocks.TryGetValue(block, out var list)) _blocks[block] = list = new List<RangeReference>();
                list.Add(range);
            }
        }

        /// <summary>A merged range that shares a cell with <paramref name="range"/>, or null.</summary>
        public RangeReference? FindOverlap(RangeReference range)
        {
            if (_ranges.Count == 0) return null;
            if (Find(_tall, range) is RangeReference tall) return tall;
            var first = range.FromRow >> BlockShift;
            var last = range.ToRow >> BlockShift;
            if (last - first >= _blocks.Count) return Find(_ranges, range); // Fewer blocks in use than the range spans.
            for (var block = first; block <= last; block++)
                if (_blocks.TryGetValue(block, out var list) && Find(list, range) is RangeReference found) return found;
            return null;
        }

        private static RangeReference? Find(List<RangeReference> list, RangeReference range)
        {
            foreach (var other in list)
                if (other.Overlaps(range)) return other;
            return null;
        }
    }
}
