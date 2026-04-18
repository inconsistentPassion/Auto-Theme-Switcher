using System;
using System.Runtime.CompilerServices;

namespace AutoThemeSwitcher.Services
{
    /// <summary>
    /// Pure-math sunrise/sunset calculator using the NOAA solar equations.
    /// No UI or system dependencies — fully testable.
    /// Trig-heavy results are cached per day to avoid redundant computation.
    /// </summary>
    public static class SunCalculator
    {
        private const double ZenithDeg = 90.833;
        private const double TwoPiOver365 = 2.0 * Math.PI / 365.0;
        private const double DegToRad = Math.PI / 180.0;

        /// <summary>
        /// Cached NOAA intermediate values for a given day.
        /// Avoids recomputing sin/cos on every 60-second tick.
        /// </summary>
        private static class Cache
        {
            public static int CachedDayOfYear;
            public static double EqTime;
            public static double Declination;
            public static bool Valid;

            public static void Ensure(int dayOfYear)
            {
                if (CachedDayOfYear == dayOfYear && Valid) return;

                double fy = TwoPiOver365 * (dayOfYear - 1);

                double cosFY = Math.Cos(fy);
                double sinFY = Math.Sin(fy);
                double cos2FY = Math.Cos(2 * fy);
                double sin2FY = Math.Sin(2 * fy);
                double cos3FY = Math.Cos(3 * fy);
                double sin3FY = Math.Sin(3 * fy);

                EqTime = 229.18 * (
                    0.000075
                    + 0.001868 * cosFY
                    - 0.032077 * sinFY
                    - 0.014615 * cos2FY
                    - 0.040849 * sin2FY);

                Declination = 0.006918
                    - 0.399912 * cosFY
                    + 0.070257 * sinFY
                    - 0.006758 * cos2FY
                    + 0.000907 * sin2FY
                    - 0.002697 * cos3FY
                    + 0.00148 * sin3FY;

                CachedDayOfYear = dayOfYear;
                Valid = true;
            }
        }

        public readonly struct SunTimes
        {
            public DateTime Sunrise { get; }
            public DateTime Sunset { get; }
            public bool IsValid { get; }

            public SunTimes(DateTime sunrise, DateTime sunset, bool isValid)
            {
                Sunrise = sunrise;
                Sunset = sunset;
                IsValid = isValid;
            }

            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            public bool IsDark(DateTime now) => !IsValid || now < Sunrise || now >= Sunset;

            public DateTime GetNextSwitch(DateTime now)
            {
                if (!IsValid) return now.Date.AddHours(6.5);
                if (now < Sunrise) return Sunrise;
                if (now < Sunset) return Sunset;
                return Sunrise.AddDays(1);
            }

            public DateTime GetLastSwitch(DateTime now)
            {
                if (!IsValid) return now.Date;
                if (now < Sunrise) return Sunset.AddDays(-1);
                if (now < Sunset) return Sunrise;
                return Sunset;
            }
        }

        public static SunTimes Calculate(DateTime date, double latitude, double longitude)
        {
            try
            {
                int dayOfYear = date.DayOfYear;
                Cache.Ensure(dayOfYear);

                double eqTime = Cache.EqTime;
                double declination = Cache.Declination;

                double latRad = latitude * DegToRad;
                double cosLat = Math.Cos(latRad);
                double sinLat = Math.Sin(latRad);
                double cosZenith = Math.Cos(ZenithDeg * DegToRad);
                double cosDecl = Math.Cos(declination);
                double sinDecl = Math.Sin(declination);

                double cosHA = (cosZenith - sinLat * sinDecl) / (cosLat * cosDecl);

                if (cosHA < -1 || cosHA > 1)
                    return default;

                double hourAngleDeg = Math.Acos(cosHA) * (180.0 / Math.PI);

                double sunriseMinutesUTC = 720 - 4 * (longitude + hourAngleDeg) - eqTime;
                double sunsetMinutesUTC = 720 - 4 * (longitude - hourAngleDeg) - eqTime;

                // Use UTC midnight of the given date for consistent calculation
                var utcDate = date.Date.ToUniversalTime();
                var sunriseUtc = utcDate.AddMinutes(sunriseMinutesUTC);
                var sunsetUtc = utcDate.AddMinutes(sunsetMinutesUTC);

                var sunrise = TimeZoneInfo.ConvertTimeFromUtc(sunriseUtc, TimeZoneInfo.Local);
                var sunset = TimeZoneInfo.ConvertTimeFromUtc(sunsetUtc, TimeZoneInfo.Local);

                return new SunTimes(sunrise, sunset, isValid: true);
            }
            catch
            {
                return default;
            }
        }

        public static SunTimes GetFallback(DateTime date)
        {
            var sunrise = date.Date.AddHours(6).AddMinutes(30);
            var sunset = date.Date.AddHours(18).AddMinutes(30);
            return new SunTimes(sunrise, sunset, isValid: true);
        }
    }
}
