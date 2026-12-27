using System;

namespace SheetStream.Internal
{
    /// <summary>
    /// Converts between <see cref="DateTime"/> and the serial numbers Excel stores in the 1900 date system.
    /// </summary>
    /// <remarks>
    /// Excel inherited from Lotus 1-2-3 the belief that 1900 was a leap year, so it has a serial (60) for
    /// 29 February 1900, a day that never existed. <see cref="DateTime.ToOADate"/> does not share the bug:
    /// from 1 March 1900 on the two agree, but before it the OLE date is one higher than Excel's serial
    /// (1 January 1900 is OLE date 2 and Excel serial 1). Writing the OLE date unchanged made January and
    /// February 1900 show one day late in Excel. Dates before 1 January 1900 cannot be represented in Excel at
    /// all (see <see cref="CanStore"/>) and are passed through unchanged, as are time-only values (a serial below 1).
    /// </remarks>
    internal static class ExcelDate
    {
        /// <summary>
        /// False for a date before 1 January 1900 (or 1904), which Excel has no number for: it shows ##### or a day that is not
        /// the one meant. 30 December 1899 is not such a date but how a time of day without one is passed around.
        /// </summary>
        public static bool CanStore(DateTime value, bool date1904)
            => value >= (date1904 ? new DateTime(1904, 1, 1) : new DateTime(1900, 1, 1)) || (!date1904 && value.Date == new DateTime(1899, 12, 30));

        /// <summary>The serial Excel uses for <paramref name="value"/>.</summary>
        public static double ToSerial(DateTime value)
        {
            var oa = value.ToOADate();
            return oa >= 2 && oa < 61 ? oa - 1 : oa;
        }

        /// <summary>Days between the starts of the two date systems: 1 January 1904 is serial 1462 in one and 0 in the other.</summary>
        private const int Days1904 = 1462;

        /// <summary>
        /// The serial for <paramref name="value"/> in a workbook that counts from 1904 when <paramref name="date1904"/>
        /// is set (files from old versions of Excel for Mac, or with that option on), otherwise the ordinary one. The
        /// 1904 system starts after the leap day that never was, so it needs no correction for it.
        /// </summary>
        public static double ToSerial(DateTime value, bool date1904) => date1904 ? value.ToOADate() - Days1904 : ToSerial(value);

        /// <summary>
        /// The date an Excel serial stands for. Serial 60, Excel's fictitious 29 February 1900, reads as
        /// 28 February because there is no real day to map it to.
        /// </summary>
        public static DateTime FromSerial(double serial)
            => DateTime.FromOADate(serial >= 1 && serial < 60 ? serial + 1 : serial);

        /// <summary>The date a stored number stands for, or false when it is outside the range of <see cref="DateTime"/>.</summary>
        public static bool TryFromSerial(double serial, bool date1904, out DateTime date)
        {
            // What FromOADate accepts: both ends are exclusive, and the last moment is less than a day before the upper one.
            var shifted = date1904 ? serial + Days1904 : serial;
            var valid = shifted > -657435 && shifted < 2958465.99999999;
            date = !valid ? default : date1904 ? DateTime.FromOADate(shifted) : FromSerial(shifted);
            return valid;
        }

        /// <summary>
        /// The duration of a number of days, rounded to the tick. <see cref="TimeSpan.FromDays(double)"/> cuts off instead,
        /// which made eleven seconds read as 10.9999999.
        /// </summary>
        public static bool TryDuration(double days, out TimeSpan duration)
        {
            var valid = Math.Abs(days) < 10_675_199; // About the range of TimeSpan.
            duration = valid ? TimeSpan.FromTicks((long)Math.Round(days * TimeSpan.TicksPerDay)) : default;
            return valid;
        }
    }
}
