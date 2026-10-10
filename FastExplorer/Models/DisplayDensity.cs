using System.Text.Json;
using System.Text.Json.Serialization;

namespace FastExplorer.Models;

[JsonConverter(typeof(DisplayDensityJsonConverter))]
public enum DisplayDensity { Compact, Standard, Comfortable }

// Invalid density values must not discard the rest of an otherwise valid settings file.
public sealed class DisplayDensityJsonConverter : JsonConverter<DisplayDensity>
{
    public override DisplayDensity Read(ref Utf8JsonReader reader, Type type, JsonSerializerOptions options)
    {
        using var value = JsonDocument.ParseValue(ref reader);
        if (value.RootElement.ValueKind == JsonValueKind.String &&
            Enum.TryParse<DisplayDensity>(value.RootElement.GetString(), true, out var density) && Enum.IsDefined(density))
            return density;
        if (value.RootElement.ValueKind == JsonValueKind.Number && value.RootElement.TryGetInt32(out var number) &&
            Enum.IsDefined((DisplayDensity)number)) return (DisplayDensity)number;
        return DisplayDensity.Standard;
    }

    public override void Write(Utf8JsonWriter writer, DisplayDensity value, JsonSerializerOptions options) =>
        writer.WriteStringValue((Enum.IsDefined(value) ? value : DisplayDensity.Standard).ToString());
}
