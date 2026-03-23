using System;

namespace AutoThemeSwitcher.Services
{
    /// <summary>
    /// Pure-math sunrise/sunset calculator using the NOAA solar equations.
    /// No UI or system dependencies — fully testable.
    /// </summary>
    public static class SunCalculator
    {
        private const double ZenithDeg = 90.833; // official sunrise/sunset zenith

        /// <summary>
        /// Result of a sunrise/sunset calculation.
        /// </summary>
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

            /// <summary>
            /// Returns true if the given time is during "dark" (before sunrise or after sunset).
            /// </summary>
            public bool IsDark(DateTime now) => !IsValid || now < Sunrise || now >= Sunset;

            /// <summary>
            /// Returns the next theme-switch time (sunrise or sunset) after <paramref name="now"/>.
            /// </summary>
            public DateTime GetNextSwitch(DateTime now)
            {
                if (!IsValid) return now.Date.AddHours(6.5); // safe fallback
                if (now < Sunrise) return Sunrise;
                if (now < Sunset) return Sunset;
                return Sunrise.AddDays(1);
            }

            /// <summary>
            /// Returns the last theme-switch time (sunrise or sunset) before or at <paramref name="now"/>.
            /// </summary>
            public DateTime GetLastSwitch(DateTime now)
            {
                if (!IsValid) return now.Date; // safe fallback
                if (now < Sunrise) return Sunset.AddDays(-1);
                if (now < Sunset) return Sunrise;
                return Sunset;
            }
        }

        /// <summary>
        /// Calculate sunrise and sunset for a given date and location.
        /// Returns IsValid=false for polar regions where sun doesn't rise or set.
        /// </summary>
        public static SunTimes Calculate(DateTime date, double latitude, double longitude)
        {
            try
            {
                var localNoon = new DateTime(date.Year, date.Month, date.Day, 12, 0, 0, DateTimeKind.Local);
                var utcNoon = localNoon.ToUniversalTime();
                int dayOfYear = utcNoon.DayOfYear;

                double fractionalYear = (2 * Math.PI / 365) * (dayOfYear - 1 + (utcNoon.Hour - 12) / 24.0);

                double eqTime = 229.18 * (
                    0.000075
                    + 0.001868 * Math.Cos(fractionalYear)
                    - 0.032077 * Math.Sin(fractionalYear)
                    - 0.014615 * Math.Cos(2 * fractionalYear)
                    - 0.040849 * Math.Sin(2 * fractionalYear));

                double declination = 0.006918
                    - 0.399912 * Math.Cos(fractionalYear)
                    + 0.070257 * Math.Sin(fractionalYear)
                    - 0.006758 * Math.Cos(2 * fractionalYear)
                    + 0.000907 * Math.Sin(2 * fractionalYear)
                    - 0.002697 * Math.Cos(3 * fractionalYear)
                    + 0.00148 * Math.Sin(3 * fractionalYear);

                double latRad = latitude * Math.PI / 180.0;
                double zenithRad = ZenithDeg * Math.PI / 180.0;

                double cosHA = (Math.Cos(zenithRad) - Math.Sin(latRad) * Math.Sin(declination))
                             / (Math.Cos(latRad) * Math.Cos(declination));

                // Polar regions: sun never rises or never sets
                if (cosHA < -1 || cosHA > 1)
                    return default;

                double hourAngleDeg = Math.Acos(cosHA) * 180.0 / Math.PI;

                double sunriseMinutesUTC = 720 - 4 * (longitude + hourAngleDeg) - eqTime;
                double sunsetMinutesUTC = 720 - 4 * (longitude - hourAngleDeg) - eqTime;

                var sunriseUtc = utcNoon.Date.AddMinutes(sunriseMinutesUTC);
                var sunsetUtc = utcNoon.Date.AddMinutes(sunsetMinutesUTC);

                var sunrise = TimeZoneInfo.ConvertTimeFromUtc(sunriseUtc, TimeZoneInfo.Local);
                var sunset = TimeZoneInfo.ConvertTimeFromUtc(sunsetUtc, TimeZoneInfo.Local);

                return new SunTimes(sunrise, sunset, isValid: true);
            }
            catch
            {
                return default;
            }
        }

        /// <summary>
        /// Fallback times when location is unavailable.
        /// </summary>
        public static SunTimes GetFallback(DateTime date)
        {
            var sunrise = date.Date.AddHours(6).AddMinutes(30);
            var sunset = date.Date.AddHours(18).AddMinutes(30);
            return new SunTimes(sunrise, sunset, isValid: true);
        }
    }
}
