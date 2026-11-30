---
title: Willkommen bei MarkdownWord
---

# Willkommen bei MarkdownWord

Mit MarkdownWord bearbeiten Sie Markdown-Dateien direkt in Word. Dieses Dokument
ist eine Markdown-Datei: Ändern Sie sie nach Belieben und speichern Sie mit
**Strg+S** – gespeichert wird wieder Markdown.

## Textformatierung

Text kann **fett**, *kursiv*, ***fett und kursiv*** oder ~~durchgestrichen~~
sein. Für `Inline-Code` gibt es auf der Registerkarte *Markdown* den Knopf
**Code**. Links sehen so aus: [MarkdownWord](https://example.com).

## Überschriften

Überschriften gibt es in sechs Ebenen. Sie werden zu `#` bis `######`.

### Dritte Ebene

#### Vierte Ebene

## Listen

- Aufzählungspunkt

- Noch ein Punkt
    - Eingerückter Punkt

1. Erster Schritt

2. Zweiter Schritt

    Ein Folgeabsatz gehört zum Listeneintrag.

## Zitate

> Ein Zitat wird eingerückt und kursiv dargestellt. *Hervorhebungen* darin
> erscheinen aufrecht.

## Code

```python
def hallo(name):
    print(f"Hallo {name}!")
```

## Tabellen

| Element     | Markdown      | Ausrichtung |
| :---------- | :-----------: | ----------: |
| Fett        | `**text**`    | rechts      |
| Kursiv      | `*text*`      | rechts      |
| Inline-Code | `` `code` ``  | rechts      |

## Fußnoten

Fußnoten werden zu echten Word-Fußnoten.[^1]

## Trennlinie

---

## Metadaten

Der graue Block ganz oben ist YAML-Frontmatter. Er nutzt die Formatvorlage
*Metadata* und wird beim Speichern wieder an den Dateianfang geschrieben.

## Eigene Formatvorlagen

Passen Sie die Formatvorlagen in diesem Dokument an und speichern Sie sie unter
**Entwurf → Dokumentformatierung → Als neuen Formatvorlagensatz speichern** mit
dem Namen **MarkdownWord**. Alle Markdown-Dateien werden dann mit Ihrem Satz
geöffnet.

[^1]: So sieht eine Fußnote aus.
