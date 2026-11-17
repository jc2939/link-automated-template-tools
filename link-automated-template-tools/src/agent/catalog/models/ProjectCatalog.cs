using System.Text.Json.Serialization;

namespace ProjectLinks.Agent;

/// <summary>The whole catalog file in memory.</summary>
public sealed class ProjectCatalog
{
    public int Version { get; set; } = 1;
    public List<Anchor> Anchors { get; set; } = [];
    public List<Link> Links { get; set; } = [];

    /// <summary>Which file this was loaded from. Set by Load; not part of the JSON.</summary>
    [JsonIgnore]
    public string Path { get; set; } = "";
}