# Navigation en graphe sur LINE_VIS_EDG

## 1. Contexte

Le tableau d'affichage montre les lignes de `LINE_VIS_EDG`. Chaque ligne est une **arête de lignage**
entre :
- un **objet source** = le tuple `(DTA_1, DTA_2, DTA_3, DTA_4)`
- un **objet cible** = le tuple `(EDG_1, EDG_2, EDG_3, EDG_4)`
- le sens porté par `EDG_DIR`

L'utilisateur ne clique pas sur une cellule isolée : il clique sur **le bloc source** ou **le bloc
cible** d'une ligne, pris comme un tout. Le nœud du graphe est donc ce tuple à 4 valeurs, pas une
valeur unique de colonne.

Comme un objet peut être source dans une ligne et cible dans une autre (c'est la mécanique normale
d'un lignage en chaîne), l'identité d'un nœud est basée **uniquement sur les 4 valeurs**, indépendamment
du fait qu'il ait été rencontré côté DTA ou côté EDG.

## 2. Modèle conceptuel

- **Nœud** = tuple `(v1, v2, v3, v4)`, identifié par une clé stable indépendante du rôle
  (source/cible) sous lequel il a été rencontré.
- **Arête de navigation** = passage de l'utilisateur d'un nœud à un autre en cliquant sur une ligne
  `LINE_VIS_EDG` qui les relie. C'est le chemin parcouru, distinct de la relation de lignage stockée
  en base.
- **Voisinage** d'un nœud `(v1..v4)` = toutes les lignes où ce tuple apparaît soit comme
  `(DTA_1..DTA_4)`, soit comme `(EDG_1..EDG_4)`.

## 3. Modèle de données C#

```csharp
public class NavigationNode
{
    public string NodeId { get; set; }         // hash stable de (v1,v2,v3,v4)
    public string[] Values { get; set; }        // [DTA_1..DTA_4] ou [EDG_1..EDG_4] tel que rencontré
    public string DisplayLabel { get; set; }     // ex: "v1 / v2 / v3 / v4" pour l'affichage
    public DateTime FirstVisitedAt { get; set; }
    public int VisitCount { get; set; } = 1;

    public static string BuildId(IEnumerable<string> values) =>
        string.Join("§", values.Select(v => (v ?? "").Trim().ToUpperInvariant()));
}

public class NavigationEdge
{
    public string EdgeId { get; set; }          // Guid
    public string FromNodeId { get; set; }
    public string ToNodeId { get; set; }
    public string LnaUid { get; set; }           // LINE_VIS_EDG.LNA_UID de la ligne cliquée
    public string LinUid { get; set; }           // LINE_VIS_EDG.LIN_UID
    public string EdgDir { get; set; }
    public int StepOrder { get; set; }
    public DateTime NavigatedAt { get; set; }
}

public class NavigationGraph
{
    public List<NavigationNode> Nodes { get; } = new();
    public List<NavigationEdge> Edges { get; } = new();
    public string CurrentNodeId { get; private set; }
    private int _stepCounter = 0;

    public NavigationNode GetOrCreateNode(string[] values)
    {
        var id = NavigationNode.BuildId(values);
        var existing = Nodes.FirstOrDefault(n => n.NodeId == id);
        if (existing != null)
        {
            existing.VisitCount++;
            return existing;
        }
        var node = new NavigationNode
        {
            NodeId = id,
            Values = values,
            DisplayLabel = string.Join(" / ", values.Where(v => !string.IsNullOrWhiteSpace(v))),
            FirstVisitedAt = DateTime.UtcNow
        };
        Nodes.Add(node);
        return node;
    }

    public void Navigate(string[] values, string lnaUid, string linUid, string edgDir)
    {
        var target = GetOrCreateNode(values);

        if (CurrentNodeId != null && CurrentNodeId != target.NodeId)
        {
            Edges.Add(new NavigationEdge
            {
                EdgeId = Guid.NewGuid().ToString(),
                FromNodeId = CurrentNodeId,
                ToNodeId = target.NodeId,
                LnaUid = lnaUid,
                LinUid = linUid,
                EdgDir = edgDir,
                StepOrder = ++_stepCounter,
                NavigatedAt = DateTime.UtcNow
            });
        }
        CurrentNodeId = target.NodeId;
    }
}
```

## 4. Algorithme de navigation (clic sur bloc source ou cible)

```
ALGORITHME NaviguerVersBloc(ligneCliquee, cote)     // cote = SOURCE ou CIBLE

  1. SI cote = SOURCE
        tuple ← [ligneCliquee.DTA_1, DTA_2, DTA_3, DTA_4]
     SINON
        tuple ← [ligneCliquee.EDG_1, EDG_2, EDG_3, EDG_4]

  2. graphe.Navigate(tuple,
                      ligneCliquee.LNA_UID,
                      ligneCliquee.LIN_UID,
                      ligneCliquee.EDG_DIR)

  3. voisins ← REQUETE SQL:
        SELECT * FROM LINE_VIS_EDG
        WHERE (ISNULL(DTA_1,'')=@v1 AND ISNULL(DTA_2,'')=@v2
               AND ISNULL(DTA_3,'')=@v3 AND ISNULL(DTA_4,'')=@v4)
           OR (ISNULL(EDG_1,'')=@v1 AND ISNULL(EDG_2,'')=@v2
               AND ISNULL(EDG_3,'')=@v3 AND ISNULL(EDG_4,'')=@v4)

  4. Rafraîchir le tableau d'affichage avec `voisins`
  5. Sauvegarder graphe en Session["NavGraph"]
  6. Mettre à jour le fil d'Ariane avec le chemin depuis CurrentNodeId

FIN
```

Côté SQL, encapsuler l'étape 3 dans une procédure dédiée (`usp_LineVis_GetNeighborsByTuple`),
paramétrée sur les 4 valeurs, plutôt que de la répéter dans le code applicatif.

## 5. Stockage en mémoire (Session)

```csharp
public static class NavigationSessionStore
{
    private const string SessionKey = "LineVis_NavGraph";

    public static NavigationGraph GetOrCreate(HttpSessionState session)
    {
        if (session[SessionKey] is NavigationGraph graph)
            return graph;

        var newGraph = new NavigationGraph();
        session[SessionKey] = newGraph;
        return newGraph;
    }

    public static void Reset(HttpSessionState session) =>
        session[SessionKey] = new NavigationGraph();
}
```

Gestion du clic dans le GridView — deux `LinkButton`/zones cliquables par ligne, une pour le bloc
source, une pour le bloc cible :

```csharp
protected void BlocSource_Click(object sender, GridViewCommandEventArgs e)
{
    var row = GetRowData(e); // DTA_1..4, EDG_1..4, LNA_UID, LIN_UID, EDG_DIR

    var graph = NavigationSessionStore.GetOrCreate(Session);
    graph.Navigate(new[] { row.Dta1, row.Dta2, row.Dta3, row.Dta4 },
                    row.LnaUid, row.LinUid, row.EdgDir);

    BindGridWithNeighbors(row.Dta1, row.Dta2, row.Dta3, row.Dta4);
    UpdateBreadcrumb(graph);
}

protected void BlocCible_Click(object sender, GridViewCommandEventArgs e)
{
    var row = GetRowData(e);

    var graph = NavigationSessionStore.GetOrCreate(Session);
    graph.Navigate(new[] { row.Edg1, row.Edg2, row.Edg3, row.Edg4 },
                    row.LnaUid, row.LinUid, row.EdgDir);

    BindGridWithNeighbors(row.Edg1, row.Edg2, row.Edg3, row.Edg4);
    UpdateBreadcrumb(graph);
}
```

## 6. Export Excel (ClosedXML)

```csharp
public static byte[] ExportGraphToExcel(NavigationGraph graph)
{
    using var wb = new XLWorkbook();

    var wsNodes = wb.Worksheets.Add("Nodes");
    wsNodes.Cell(1, 1).Value = "NodeId";
    wsNodes.Cell(1, 2).Value = "Valeur1";
    wsNodes.Cell(1, 3).Value = "Valeur2";
    wsNodes.Cell(1, 4).Value = "Valeur3";
    wsNodes.Cell(1, 5).Value = "Valeur4";
    wsNodes.Cell(1, 6).Value = "NbVisites";
    wsNodes.Cell(1, 7).Value = "PremiereVisite";

    int r = 2;
    foreach (var n in graph.Nodes)
    {
        wsNodes.Cell(r, 1).Value = n.NodeId;
        for (int i = 0; i < n.Values.Length; i++)
            wsNodes.Cell(r, 2 + i).Value = n.Values[i];
        wsNodes.Cell(r, 6).Value = n.VisitCount;
        wsNodes.Cell(r, 7).Value = n.FirstVisitedAt;
        r++;
    }

    var wsEdges = wb.Worksheets.Add("Edges");
    wsEdges.Cell(1, 1).Value = "Ordre";
    wsEdges.Cell(1, 2).Value = "De";
    wsEdges.Cell(1, 3).Value = "Vers";
    wsEdges.Cell(1, 4).Value = "LNA_UID";
    wsEdges.Cell(1, 5).Value = "LIN_UID";
    wsEdges.Cell(1, 6).Value = "EDG_DIR";
    wsEdges.Cell(1, 7).Value = "Date";

    r = 2;
    foreach (var edge in graph.Edges.OrderBy(x => x.StepOrder))
    {
        wsEdges.Cell(r, 1).Value = edge.StepOrder;
        wsEdges.Cell(r, 2).Value = edge.FromNodeId;
        wsEdges.Cell(r, 3).Value = edge.ToNodeId;
        wsEdges.Cell(r, 4).Value = edge.LnaUid;
        wsEdges.Cell(r, 5).Value = edge.LinUid;
        wsEdges.Cell(r, 6).Value = edge.EdgDir;
        wsEdges.Cell(r, 7).Value = edge.NavigatedAt;
        r++;
    }

    wsNodes.Columns().AdjustToContents();
    wsEdges.Columns().AdjustToContents();

    using var ms = new MemoryStream();
    wb.SaveAs(ms);
    return ms.ToArray();
}
```

```csharp
protected void BtnExportExcel_Click(object sender, EventArgs e)
{
    var graph = NavigationSessionStore.GetOrCreate(Session);
    var bytes = ExportGraphToExcel(graph);

    Response.Clear();
    Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    Response.AddHeader("content-disposition", "attachment;filename=navigation_graphe.xlsx");
    Response.BinaryWrite(bytes);
    Response.End();
}
```

## 7. Export graphe (JSON pour Highcharts networkgraph)

```csharp
public static object BuildHighchartsPayload(NavigationGraph graph)
{
    var nodes = graph.Nodes.Select(n => new
    {
        id = n.NodeId,
        name = n.DisplayLabel,
        marker = new { radius = 6 + Math.Min(n.VisitCount, 10) }
    });

    var links = graph.Edges
        .OrderBy(e => e.StepOrder)
        .Select(e => new[] { e.FromNodeId, e.ToNodeId });

    return new { nodes, links };
}
```

```js
Highcharts.chart('graphContainer', {
  chart: { type: 'networkgraph' },
  series: [{
    dataLabels: { enabled: true, linkFormat: '' },
    nodes: payload.nodes,
    data: payload.links
  }]
});
```

## 8. Exigences fonctionnelles

| ID     | Exigence                                                                            |
|--------|----------------------------------------------------------------------------------------|
| GRF-01 | Un clic sur le bloc source (DTA_1..4) ou cible (EDG_1..4) crée/màj un nœud du graphe   |
| GRF-02 | L'identité d'un nœud repose sur les 4 valeurs, indépendamment du rôle source/cible     |
| GRF-03 | Chaque navigation entre deux nœuds crée une arête horodatée et ordonnée               |
| GRF-04 | Le graphe est conservé en Session tant que l'utilisateur ne le réinitialise pas       |
| GRF-05 | Export Excel à deux onglets (Nodes / Edges), disponible à tout moment                |
| GRF-06 | Rendu graphique interactif (Highcharts networkgraph) reflétant le graphe en Session   |
| GRF-07 | Un bouton "Réinitialiser le graphe" vide la Session et redémarre la trace            |

## 9. Points d'attention

- **NULL dans le tuple** : `DTA_3`/`EDG_3` etc. peuvent être `NULL` — normaliser (`ISNULL(..,'')`)
  à la fois pour la clé de nœud (`BuildId`) et pour la requête SQL de voisinage, sinon deux tuples
  avec des `NULL` à des positions différentes seraient traités comme identiques.
- **Objet source = objet cible ailleurs** : c'est le comportement voulu (chaînage de lignage), donc
  ne pas re-séparer les nœuds par rôle — un même tuple rencontré comme cible ici et source plus loin
  doit fusionner en un seul nœud.
- **Taille du graphe** : plafonner à ~500 étapes (comme `LINE_VIS_NavigationHistory`) pour éviter une
  Session trop lourde en navigation longue.
- **Cycles** : possibles et normaux dans un DAG de lignage parcouru par clics ; `networkgraph` de
  Highcharts les gère nativement.
- **Index SQL** : la requête de voisinage filtre sur 8 colonnes (`DTA_1..4`, `EDG_1..4`) — vérifier
  qu'un index composite existe sur ces colonnes, sinon prévoir un scan coûteux sur une table de
  162 817+ lignes.
