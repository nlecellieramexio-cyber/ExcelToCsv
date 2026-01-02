
# Excel → Fichier plat (CSV/TXT) — Projet Maven

Projet Java (Maven) qui lit un fichier **Excel (XLS/XLSX)** et écrit un **fichier plat** au format **CSV** ou **TXT**.

## Prérequis
- JDK **17** (ou 21) installé (`java -version`)
- Maven installé (`mvn -version`)
- (Optionnel) Visual Studio Code + Extension Pack for Java

## Build
```bash
mvn clean package
```
Le JAR exécutable sera généré dans `target/excel-to-flatfile-1.0.0-shaded.jar`.

## Usage
```bash
java -jar target/excel-to-flatfile-1.0.0-shaded.jar   --input chemin/vers/data.xlsx   --output chemin/vers/output.csv   --sep ';'   --sheetindex 0   --includeHeader true   --datefmt yyyy-MM-dd   --trim true
```

### Paramètres
- `--input` : chemin du fichier Excel d'entrée (**obligatoire**)
- `--output` : chemin du fichier CSV/TXT de sortie (**obligatoire**)
- `--sep` : séparateur (`;`, `,`, `	`, `|`… par défaut `;`)
- `--sheetindex` : index de la feuille (0 par défaut)
- `--sheetname` : **nom** de la feuille (prioritaire sur index)
- `--includeHeader` : inclure la première ligne (true par défaut). Si `false`, la première ligne est ignorée.
- `--datefmt` : format des dates (défaut `yyyy-MM-dd`)
- `--trim` : applique un trim sur les valeurs (défaut `true`)

## Notes
- La conversion utilise **Apache POI** pour lire XLS/XLSX et **OpenCSV** pour écrire le fichier plat.
- Pour des fichiers **très volumineux** (plusieurs centaines de milliers de lignes), on peut basculer vers la lecture **SAX** (événementielle) de POI.

## Structure
```
excel-to-flatfile/
├─ pom.xml
├─ src/
│  ├─ main/java/com/nlec/app/ExcelToCsv.java
│  └─ test/java/ (placeholder)
└─ .vscode/ (facultatif)
```

## Licence
Utilisation libre pour un usage interne.
