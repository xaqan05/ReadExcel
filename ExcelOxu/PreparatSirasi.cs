using System.Text;
using System.Text.RegularExpressions;
using Newtonsoft.Json;

namespace ExcelOxu;

/// <summary>
/// Hesabatlarda dərmanları Mappings/preparatSirasi.json faylındakı sıra ilə düzür.
/// Siyahıda tapılmayan dərmanlar ən altda, öz aralarında əlifba sırası ilə qalır.
/// Adlar kiril və ya latın əlifbasında ola bilər: müqayisədən əvvəl hər iki tərəf
/// eyni latın "skeletinə" çevrilir (məs. "Аэромакс", "Aeromax", "aeromaks" eyni sayılır).
/// </summary>
public static class PreparatSirasi
{
    private class Preparat
    {
        [JsonProperty("ad")]
        public string Ad { get; set; } = "";

        [JsonProperty("aliaslar")]
        public List<string>? Aliaslar { get; set; }
    }

    private record Alias(int Index, string[] Tokens);

    private static List<Alias>? _aliases;

    private static List<Alias> LoadAliases()
    {
        if (_aliases != null)
            return _aliases;

        var result = new List<Alias>();
        string path = Path.Combine(Application.StartupPath, "Mappings", "preparatSirasi.json");

        try
        {
            if (File.Exists(path))
            {
                var list = JsonConvert.DeserializeObject<List<Preparat>>(File.ReadAllText(path)) ?? new();
                for (int i = 0; i < list.Count; i++)
                {
                    var names = new List<string> { list[i].Ad };
                    if (list[i].Aliaslar != null)
                        names.AddRange(list[i].Aliaslar!);

                    foreach (var name in names)
                    {
                        var tokens = Tokenize(name);
                        if (tokens.Length > 0)
                            result.Add(new Alias(i, tokens));
                    }
                }
            }
            else
            {
                MessageBox.Show($"Preparat sırası faylı tapılmadı:\n{path}\nDərmanlar əlifba sırası ilə düzüləcək.",
                    "Xəbərdarlıq", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show("Preparat sırası faylı oxunarkən xəta:\n" + ex.Message + "\nDərmanlar əlifba sırası ilə düzüləcək.",
                "Xəbərdarlıq", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        _aliases = result;
        return result;
    }

    /// <summary>Dərman adlarını siyahı sırası ilə qaytarır, siyahıda olmayanlar ən altda.</summary>
    public static List<T> Sirala<T>(IEnumerable<T> drugNames) where T : class?
    {
        var aliases = LoadAliases();
        return drugNames
            .Select(n => new { Name = n, Index = FindIndex(n as string ?? "", aliases) })
            .OrderBy(x => x.Index)
            .ThenBy(x => x.Name as string)
            .Select(x => x.Name)
            .ToList();
    }

    private static int FindIndex(string drugName, List<Alias> aliases)
    {
        var nameTokens = Tokenize(drugName);
        if (nameTokens.Length == 0)
            return int.MaxValue;

        int bestIndex = int.MaxValue;
        int bestScore = 0;

        foreach (var alias in aliases)
        {
            // Dərmanın brend adı (aliasın ilk sözü) adın ilk iki sözündən birinə uyğun gəlməlidir.
            bool brandMatches = nameTokens.Take(2).Any(t => TokenMatches(alias.Tokens[0], t));
            if (!brandMatches)
                continue;

            // Qalan sözlər (krem, şam, 25/125 və s.) dəqiqləşdirmə üçündür: nə qədər çox uyğun gələrsə, o qədər yaxşı.
            int score = 1 + alias.Tokens.Skip(1).Count(a => nameTokens.Any(t => TokenMatches(a, t)));
            if (score > bestScore || (score == bestScore && alias.Index < bestIndex))
            {
                bestScore = score;
                bestIndex = alias.Index;
            }
        }

        return bestIndex;
    }

    private static bool TokenMatches(string aliasToken, string nameToken)
    {
        if (aliasToken == nameToken)
            return true;
        // Qısa sözlər (A, N, R, 5) yalnız tam uyğunluqla; uzunlar başlanğıcla (ampul ↔ ampula).
        return aliasToken.Length >= 4 && nameToken.StartsWith(aliasToken);
    }

    private static readonly Dictionary<char, string> Cyrillic = new()
    {
        ['а'] = "a", ['б'] = "b", ['в'] = "v", ['г'] = "g", ['д'] = "d", ['е'] = "e", ['ё'] = "yo",
        ['ж'] = "j", ['з'] = "z", ['и'] = "i", ['й'] = "y", ['к'] = "k", ['л'] = "l", ['м'] = "m",
        ['н'] = "n", ['о'] = "o", ['п'] = "p", ['р'] = "r", ['с'] = "s", ['т'] = "t", ['у'] = "u",
        ['ф'] = "f", ['х'] = "h", ['ц'] = "s", ['ч'] = "ç", ['ш'] = "ş", ['щ'] = "ş", ['ъ'] = "",
        ['ы'] = "i", ['ь'] = "", ['э'] = "e", ['ю'] = "yu", ['я'] = "ya",
        ['ә'] = "ə", ['ғ'] = "ğ", ['ү'] = "ü", ['ө'] = "ö", ['һ'] = "h", ['ј'] = "y", ['ҹ'] = "c", ['ҝ'] = "g",
        ['і'] = "i",
    };

    /// <summary>
    /// Adı müqayisə üçün sözlərə bölür. Kiril → latın, Azərbaycan hərfləri sadələşdirilir,
    /// eyni səslənən yazılışlar birləşdirilir (q/g/k, x/ks, c/k/s, d/t), təkrar hərflər birə endirilir.
    /// </summary>
    private static string[] Tokenize(string text)
    {
        if (string.IsNullOrWhiteSpace(text))
            return Array.Empty<string>();

        var sb = new StringBuilder();
        foreach (char ch in text.ToLowerInvariant())
        {
            if (Cyrillic.TryGetValue(ch, out var lat))
                sb.Append(lat);
            else
                sb.Append(ch);
        }

        string s = sb.ToString()
            .Replace("ə", "e").Replace("ı", "i").Replace("i̇", "i").Replace("ö", "o")
            .Replace("ü", "u").Replace("ç", "c").Replace("ş", "s").Replace("ğ", "g");

        s = s.Replace("ph", "f").Replace("sh", "s");
        s = Regex.Replace(s, "c(?=[eiy])", "s");
        s = s.Replace("c", "k").Replace("q", "k").Replace("g", "k").Replace("x", "ks").Replace("d", "t");

        // Rəqəmlə hərfi ayır (50ml → 50 ml), hərf/rəqəm olmayan hər şeyi boşluq et.
        s = Regex.Replace(s, @"(?<=\d)(?=[a-z])|(?<=[a-z])(?=\d)", " ");
        s = Regex.Replace(s, @"[^a-z0-9]+", " ");
        s = Regex.Replace(s, @"([a-z])\1+", "$1");

        return s.Split(' ', StringSplitOptions.RemoveEmptyEntries);
    }
}
