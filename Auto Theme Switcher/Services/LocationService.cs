using System;
using System.Diagnostics;
using System.IO;
using System.Text.Json;
using System.Threading.Tasks;
using Windows.Devices.Geolocation;

namespace AutoThemeSwitcher.Services
{
    public class LocationData
    {
        public double Latitude { get; set; }
        public double Longitude { get; set; }
        public string Location { get; set; } = string.Empty;
        public DateTime LastUpdated { get; set; }
    }

    /// <summary>
    /// Handles geolocation fetching, caching, and persistence.
    /// Falls back to stored data when live location is unavailable.
    /// </summary>
    public class LocationService
    {
        private const double ChangeThreshold = 0.001; // ~111 meters
        private const int CacheExpirationHours = 6;

        // Shared options — avoids allocating a new instance every save
        private static readonly JsonSerializerOptions JsonOpts = new() { WriteIndented = true };

        private double? _latitude;
        private double? _longitude;
        private string _displayName = string.Empty;
        private DateTime _lastFetch;

        public double? Latitude => _latitude;
        public double? Longitude => _longitude;
        public string DisplayName => _displayName;
        public bool HasLocation => _latitude.HasValue && _longitude.HasValue;

        public bool IsStale => DateTime.UtcNow.Subtract(_lastFetch).TotalHours >= CacheExpirationHours;

        /// <summary>
        /// Fetches current location from Windows geolocation API.
        /// Falls back to cached data on failure. Persists to disk on success.
        /// </summary>
        public async Task RefreshAsync()
        {
            double? newLat = null;
            double? newLon = null;
            string newName = string.Empty;
            bool fetched = false;

            try
            {
                var geolocator = new Geolocator { DesiredAccuracyInMeters = 100 };
                var position = await geolocator.GetGeopositionAsync();

                newLat = position.Coordinate.Point.Position.Latitude;
                newLon = position.Coordinate.Point.Position.Longitude;

                var geopoint = new Geopoint(new BasicGeoposition
                {
                    Latitude = newLat.Value,
                    Longitude = newLon.Value
                });

                var mapTask = Windows.Services.Maps.MapLocationFinder.FindLocationsAtAsync(geopoint);
                if (await Task.WhenAny(mapTask, Task.Delay(5000)) == mapTask)
                {
                    var result = mapTask.Result;
                    if (result?.Locations.Count > 0)
                    {
                        var addr = result.Locations[0].Address;
                        newName = $"{addr.Town ?? addr.Region ?? "Unknown"}, {addr.Country ?? "Unknown"}";
                    }
                }

                if (string.IsNullOrEmpty(newName))
                    newName = $"({newLat:F2}, {newLon:F2})";

                fetched = true;
                _lastFetch = DateTime.UtcNow;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Location fetch failed: {ex.Message}");
            }

            if (!fetched)
            {
                LoadFromDisk();
                return;
            }

            // Only update if location changed significantly
            if (_latitude.HasValue && _longitude.HasValue)
            {
                if (Math.Abs(newLat!.Value - _latitude.Value) < ChangeThreshold &&
                    Math.Abs(newLon!.Value - _longitude.Value) < ChangeThreshold)
                {
                    Debug.WriteLine("Location unchanged; keeping cache.");
                    return;
                }
            }

            _latitude = newLat;
            _longitude = newLon;
            _displayName = newName;
            SaveToDisk();
            Debug.WriteLine($"Location updated: {_displayName}");
        }

        private static string DataFolder =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "AutoThemeSwitcher");

        private static string DataFile => Path.Combine(DataFolder, "location.json");

        private void SaveToDisk()
        {
            try
            {
                Directory.CreateDirectory(DataFolder);
                var now = DateTime.UtcNow;
                var data = new LocationData
                {
                    Latitude = _latitude!.Value,
                    Longitude = _longitude!.Value,
                    Location = _displayName,
                    LastUpdated = now
                };
                var json = JsonSerializer.Serialize(data, JsonOpts);

                // Atomic write: write to temp, then move
                var tmpFile = DataFile + ".tmp";
                File.WriteAllText(tmpFile, json);
                File.Move(tmpFile, DataFile, overwrite: true);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Location save failed: {ex.Message}");
            }
        }

        private void LoadFromDisk()
        {
            try
            {
                if (!File.Exists(DataFile)) return;
                var json = File.ReadAllText(DataFile);
                var data = JsonSerializer.Deserialize<LocationData>(json, JsonOpts);
                if (data != null)
                {
                    _latitude = data.Latitude;
                    _longitude = data.Longitude;
                    _displayName = data.Location;
                    _lastFetch = data.LastUpdated; // use stored timestamp for IsStale check
                    Debug.WriteLine($"Loaded cached location: {_displayName}");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Location load failed: {ex.Message}");
            }

            if (!HasLocation)
                _displayName = "Unknown location";
        }
    }
}
