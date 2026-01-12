import sys
import zipfile
import json
from pathlib import Path

import pandas as pd
import matplotlib.pyplot as plt


# -----------------------------
# Logger Markdown (stdout -> md)
# -----------------------------
log_path = Path("rapport_execution.md")
log = open(log_path, "w", encoding="utf-8")

def md_write(s: str):
    log.write(s)
    log.flush()

class Logger:
    def write(self, message):
        sys.__stdout__.write(message)  # terminal
        log.write(message)            # fichier md
        log.flush()

    def flush(self):
        pass

sys.stdout = Logger()

# Dossier images pour graphiques
images_dir = Path("rapport_images")
images_dir.mkdir(exist_ok=True)

# En-tête rapport
md_write("# Rapport d'exécution du projet Spotify\n\n")
md_write("## Logs d'exécution\n\n")
md_write("```text\n")



# -----------------------------
# 1) Extraction ZIP Spotify
# -----------------------------
zip_path = Path(r"C:\Users\user\Downloads\spotify_dernière.zip")

extract_dir = zip_path.parent / "spotify_extracted"
extract_dir.mkdir(exist_ok=True)

with zipfile.ZipFile(zip_path, "r") as z:
    z.extractall(extract_dir)

print("ZIP extrait dans :", extract_dir)

# Trouver les fichiers d’historique
json_files = list(extract_dir.rglob("*.json"))
history_files = [f for f in json_files if "stream" in f.name.lower() and "history" in f.name.lower()]

print("Fichiers d'historique trouvés :", len(history_files))
for f in history_files[:10]:
    print("-", f.name)

# Charger et concaténer
rows = []
for f in history_files:
    try:
        data = json.loads(f.read_text(encoding="utf-8"))
    except UnicodeDecodeError:
        # fallback si certains json sont en utf-8-sig
        data = json.loads(f.read_text(encoding="utf-8-sig"))

    if isinstance(data, list):
        rows.extend(data)

df = pd.DataFrame(rows)

print("Taille brute :", df.shape)
print("Colonnes :", list(df.columns))

# Adapter au format de ta base actuelle (même logique, juste sécurisé)
if "ts" in df.columns and "ms_played" in df.columns:
    pass
elif "endTime" in df.columns and "msPlayed" in df.columns:
    df = df.rename(columns={
        "endTime": "ts",
        "msPlayed": "ms_played",
        "artistName": "master_metadata_album_artist_name",
        "trackName": "master_metadata_track_name",
        "albumName": "master_metadata_album_album_name",
    })

# -----------------------------
# 2) Export Excel
# -----------------------------
out_xlsx = zip_path.parent / "spotify_history.xlsx"
df.to_excel(out_xlsx, index=False)

print("Excel créé :", out_xlsx)
print("Taille finale :", df.shape)

# Ferme le bloc logs
md_write("\n```\n\n")


# -----------------------------
# 3) Recharger Excel (même logique)
# -----------------------------
md_write("## Chargement des données\n\n")
try:
    df = pd.read_excel(out_xlsx)
    md_write(f"- Fichier chargé : `{out_xlsx}`\n")
    md_write(f"- Taille : **{df.shape[0]} lignes** × **{df.shape[1]} colonnes**\n\n")
except Exception as e:
    md_write(f"❌ Erreur lors du chargement Excel : `{e}`\n")
    raise

# Afficher un aperçu dans le markdown
md_write("### Aperçu (5 premières lignes)\n\n")
md_write(df.head(5).to_markdown(index=False))
md_write("\n\n")


# -----------------------------
# 4) Préparations colonnes temps (ORDRE corrigé)
# -----------------------------
# Convertir ts en datetime si possible
if "ts" in df.columns:
    df["ts"] = pd.to_datetime(df["ts"], errors="coerce")
else:
    # On garde la logique générale, mais si ts absent on ne peut pas faire les analyses temporelles
    md_write("⚠️ Colonne `ts` absente : analyses temporelles limitées.\n\n")

# minutes dépend de ms_played
if "ms_played" in df.columns:
    df["minutes"] = df["ms_played"] / 60000
else:
    md_write("⚠️ Colonne `ms_played` absente : calculs de durée impossibles.\n\n")

# colonnes utiles
if "ts" in df.columns:
    df["hour"] = df["ts"].dt.hour
    df["day"] = df["ts"].dt.day_name()


# -----------------------------
# 5) Profil général d’écoute
# -----------------------------
md_write("## Profil général d’écoute\n\n")

# Temps total écouté (en heures)
if "minutes" in df.columns:
    total_hours = df["minutes"].sum() / 60
else:
    total_hours = float("nan")

# Nombre total de morceaux
total_tracks = len(df)

# Nombre d’artistes différents
if "master_metadata_album_artist_name" in df.columns:
    unique_artists = df["master_metadata_album_artist_name"].nunique()
else:
    unique_artists = float("nan")

# Nombre de jours actifs
if "ts" in df.columns:
    active_days = df["ts"].dt.date.nunique()
else:
    active_days = float("nan")

md_write(f"- Temps total écouté (heures) : **{round(total_hours, 1) if pd.notna(total_hours) else 'N/A'}**\n")
md_write(f"- Nombre total de morceaux : **{total_tracks}**\n")
md_write(f"- Nombre d'artistes différents : **{int(unique_artists) if pd.notna(unique_artists) else 'N/A'}**\n")
md_write(f"- Nombre de jours d'écoute : **{int(active_days) if pd.notna(active_days) else 'N/A'}**\n\n")

print("Temps total écouté (heures) :", round(total_hours, 1) if pd.notna(total_hours) else "N/A")
print("Nombre total de morceaux :", total_tracks)
print("Nombre d'artistes différents :", unique_artists if pd.notna(unique_artists) else "N/A")
print("Nombre de jours d'écoute :", active_days if pd.notna(active_days) else "N/A")


# -----------------------------
# 6) Habitudes temporelles (graphiques -> fichiers + embed md)
# -----------------------------
md_write("## Habitudes temporelles\n\n")

def save_plot(figpath: Path, title: str):
    plt.tight_layout()
    plt.savefig(figpath, dpi=150)
    plt.close()
    md_write(f"### {title}\n\n")
    md_write(f"![{title}]({figpath.as_posix()})\n\n")

# Écoute par heure
if {"hour", "minutes"}.issubset(df.columns):
    by_hour = df.groupby("hour")["minutes"].sum()
    by_hour.plot(kind="bar", title="Écoute par heure")
    plt.xlabel("Heure")
    plt.ylabel("Minutes écoutées")
    save_plot(images_dir / "ecoute_par_heure.png", "Écoute par heure")
else:
    md_write("⚠️ Impossible de tracer l'écoute par heure (colonnes manquantes).\n\n")

# Écoute par jour
if {"day", "minutes"}.issubset(df.columns):
    by_day = df.groupby("day")["minutes"].sum()
    by_day.plot(kind="bar", title="Écoute par jour")
    plt.xlabel("Jour")
    plt.ylabel("Minutes écoutées")
    save_plot(images_dir / "ecoute_par_jour.png", "Écoute par jour")
else:
    md_write("⚠️ Impossible de tracer l'écoute par jour (colonnes manquantes).\n\n")


# -----------------------------
# 7) Skips (engagement)
# -----------------------------
md_write("## Skips (engagement d'écoute)\n\n")

if "ms_played" in df.columns:
    df["quick_skip"] = df["ms_played"] < 30000
    quick_skip_rate = df["quick_skip"].mean() * 100
    md_write(f"- Taux de skip rapide global : **{round(quick_skip_rate, 2)} %**\n\n")
    print("Taux de skip rapide global :", round(quick_skip_rate, 2), "%")
else:
    md_write("⚠️ Colonne `ms_played` absente : skip rapide non calculable.\n\n")


# Artistes connus (>= 20 écoutes)
if "master_metadata_album_artist_name" in df.columns and "quick_skip" in df.columns:
    artist_counts = df["master_metadata_album_artist_name"].value_counts()
    known_artists = artist_counts[artist_counts >= 20].index
    df["known_artist"] = df["master_metadata_album_artist_name"].isin(known_artists)

    skip_comparison = df.groupby("known_artist")["quick_skip"].mean() * 100

    md_write("### Skips vs artistes connus\n\n")
    md_write(skip_comparison.rename({False: "Artiste peu écouté", True: "Artiste connu"}).to_frame("Taux de skip (%)").to_markdown())
    md_write("\n\n")
else:
    md_write("⚠️ Impossible de comparer les skips artistes connus (colonnes manquantes).\n\n")


# -----------------------------
# 8) reason_start / reason_end (graphiques)
# -----------------------------
md_write("## Raisons de démarrage / arrêt\n\n")

# reason_start
if "reason_start" in df.columns:
    start_counts = df["reason_start"].value_counts()
    start_counts.plot(kind="bar", title="Raisons de démarrage des morceaux")
    plt.xlabel("reason_start")
    plt.ylabel("Nombre de morceaux")
    save_plot(images_dir / "reason_start.png", "Raisons de démarrage des morceaux")
else:
    md_write("⚠️ Colonne `reason_start` absente : graphique non disponible.\n\n")

# reason_end
if "reason_end" in df.columns:
    end_counts = df["reason_end"].value_counts()
    end_counts.plot(kind="bar", title="Raisons d'arrêt des morceaux")
    plt.xlabel("reason_end")
    plt.ylabel("Nombre de morceaux")
    save_plot(images_dir / "reason_end.png", "Raisons d'arrêt des morceaux")
else:
    md_write("⚠️ Colonne `reason_end` absente : graphique non disponible.\n\n")


# -----------------------------
# 9) Distinguer vrais skips fwdbtn
# -----------------------------
md_write("## Vrais vs faux skips (fwdbtn)\n\n")

if {"reason_end", "quick_skip"}.issubset(df.columns):
    true_skips = df[(df["reason_end"] == "fwdbtn") & (df["quick_skip"] == True)]
    total_fwdbtn = (df["reason_end"] == "fwdbtn").sum()
    real_fwdbtn = len(true_skips)

    md_write(f"- Nombre total de fwdbtn : **{int(total_fwdbtn)}**\n")
    md_write(f"- Nombre de vrais skips : **{int(real_fwdbtn)}**\n")
    md_write(f"- Pourcentage de vrais skips : **{round(real_fwdbtn / total_fwdbtn * 100, 2) if total_fwdbtn else 0} %**\n\n")

    print("Nombre total de fwdbtn :", total_fwdbtn)
    print("Nombre de vrais skips :", real_fwdbtn)
    print("Pourcentage de vrais skips :", round(real_fwdbtn / total_fwdbtn * 100, 2) if total_fwdbtn else 0, "%")

    # Graphe corrigé
    df["reason_end_detailed"] = df["reason_end"]
    mask_fwdbtn = df["reason_end"] == "fwdbtn"
    df.loc[mask_fwdbtn & (df["quick_skip"] == True), "reason_end_detailed"] = "fwdbtn (vrai skip)"
    df.loc[mask_fwdbtn & (df["quick_skip"] == False), "reason_end_detailed"] = "fwdbtn (faux skip)"

    detailed_counts = df["reason_end_detailed"].value_counts()
    detailed_counts.plot(kind="bar", title="Raisons de fin avec vrais et faux skips")
    plt.xlabel("Raison de fin")
    plt.ylabel("Nombre de morceaux")
    save_plot(images_dir / "reason_end_detailed.png", "Raisons de fin avec vrais et faux skips")
else:
    md_write("⚠️ Colonnes `reason_end` / `quick_skip` absentes : analyse fwdbtn impossible.\n\n")


# -----------------------------
# 10) Shuffle
# -----------------------------
md_write("## Shuffle\n\n")
if "shuffle" in df.columns:
    shuffle_rate = df["shuffle"].mean() * 100
    md_write(f"- Taux de shuffle : **{round(shuffle_rate, 2)} %**\n\n")
    print("Taux de shuffle :", round(shuffle_rate, 2), "%")
else:
    md_write("⚠️ Colonne `shuffle` absente : taux de shuffle non calculable.\n\n")


# -----------------------------
# 11) Répétitions / nostalgie
# -----------------------------
md_write("## Répétitions et “nostalgie”\n\n")

if "master_metadata_track_name" in df.columns:
    track_counts = df["master_metadata_track_name"].value_counts()

    md_write("### Statistiques sur le nombre d'écoutes par morceau\n\n")
    md_write(track_counts.describe().to_frame("Valeur").to_markdown())
    md_write("\n\n")

    top_repeated = track_counts.head(10)
    md_write("### Top 10 morceaux les plus répétés\n\n")
    md_write(top_repeated.to_frame("Nombre d'écoutes").to_markdown())
    md_write("\n\n")

    # indicateur nostalgie
    if "minutes" in df.columns:
        top10_tracks = top_repeated.index
        top10_minutes = df[df["master_metadata_track_name"].isin(top10_tracks)]["minutes"].sum()
        total_minutes = df["minutes"].sum()
        nostalgia_score = (top10_minutes / total_minutes * 100) if total_minutes else 0

        md_write(f"- Part du temps sur tes 10 morceaux préférés : **{round(nostalgia_score, 2)} %**\n\n")
        print("Part du temps sur tes 10 morceaux préférés :", round(nostalgia_score, 2), "%")
    else:
        md_write("⚠️ Colonne `minutes` absente : indicateur nostalgie non calculable.\n\n")
else:
    md_write("⚠️ Colonne `master_metadata_track_name` absente : analyses répétitions impossibles.\n\n")


# -----------------------------
# 12) Qui lance la musique : toi ou Spotify ?
# -----------------------------
md_write("## Qui lance la musique : toi ou Spotify ?\n\n")

if "reason_start" in df.columns:
    start_counts_pct = df["reason_start"].value_counts(normalize=True) * 100
    md_write("### Répartition des reason_start (en %)\n\n")
    md_write(start_counts_pct.to_frame("Pourcentage (%)").to_markdown())
    md_write("\n\n")

    user_starts = df["reason_start"].isin(["clickrow", "playbtn"]).mean() * 100
    algo_starts = df["reason_start"].isin(["autoplay", "trackdone"]).mean() * 100

    md_write(f"- Démarrages par l'utilisateur : **{round(user_starts, 2)} %**\n")
    md_write(f"- Démarrages par Spotify : **{round(algo_starts, 2)} %**\n\n")

    print("Démarrages par l'utilisateur :", round(user_starts, 2), "%")
    print("Démarrages par Spotify :", round(algo_starts, 2), "%")
else:
    md_write("⚠️ Colonne `reason_start` absente : analyse utilisateur vs Spotify impossible.\n\n")


# -----------------------------
# 13) Est-ce que Spotify propose des bons morceaux (skip vs algo_start)
# -----------------------------
md_write("## Qualité des recommandations (skip vs algo_start)\n\n")

if {"reason_start", "quick_skip"}.issubset(df.columns):
    df["algo_start"] = df["reason_start"].isin(["autoplay", "trackdone"])
    algo_skip = df.groupby("algo_start")["quick_skip"].mean() * 100

    md_write(algo_skip.rename({False: "Démarrage utilisateur", True: "Démarrage Spotify"}).to_frame("Taux de skip (%)").to_markdown())
    md_write("\n\n")
else:
    md_write("⚠️ Colonnes `reason_start` et/ou `quick_skip` absentes : comparaison impossible.\n\n")


# -----------------------------
# Fin
# -----------------------------
md_write("---\n")
md_write(f"Rapport généré dans : `{log_path.resolve()}`\n")

# Important : fermer proprement
md_write("\n```\n")
# ===========================
# Export du rapport en HTML
# ===========================
from pathlib import Path
import markdown

md_file = Path("rapport_execution.md")
html_file = Path("rapport_execution.html")

md_text = md_file.read_text(encoding="utf-8")

html = markdown.markdown(
    md_text,
    extensions=["tables", "fenced_code"]
)

html_file.write_text(
    f"""
<html>
<head>
<meta charset="utf-8">
<title>Rapport Spotify</title>
<style>
body {{
    font-family: Arial, sans-serif;
    margin: 40px;
}}
h1, h2, h3 {{
    color: #1DB954;
}}
table {{
    border-collapse: collapse;
    width: 100%;
    margin: 20px 0;
}}
th, td {{
    border: 1px solid #ccc;
    padding: 8px;
    text-align: left;
}}
th {{
    background-color: #f2f2f2;
}}
img {{
    max-width: 100%;
}}
code {{
    background: #f4f4f4;
    padding: 4px;
}}
</style>
</head>
<body>
{html}
</body>
</html>
""",
    encoding="utf-8"
)

print("Rapport HTML généré :", html_file.resolve())

log.close()
sys.stdout = sys.__stdout__
