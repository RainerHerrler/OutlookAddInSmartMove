# Hinweise für Agents

## Vor jedem Commit: Prüfung auf persönliche und sensible Daten

Ins Repository gehört nur der reine Code, so wie ihn auch andere verwenden können. Vor jedem Commit:

1. Mit `git status` und `git diff --cached` **jede** Datei und jede Änderung prüfen, die committet werden soll. Nicht pauschal `git add -A` / `git add .` verwenden, ohne den Inhalt angesehen zu haben.
2. Nichts committen, was Folgendes enthält:
   - Persönliche Daten: echte Namen, E-Mail-Adressen, Telefonnummern, Postadressen, Ordnernamen oder Inhalte aus dem eigenen Postfach
   - Exportierte E-Mails, Markdown-Exporte, Screenshots oder Logs mit echten Inhalten
   - Zugangsdaten, Tokens, API-Keys, Passwörter, Zertifikate, Signaturschlüssel
   - Lokale Pfade mit Benutzernamen (z. B. `C:\Users\<name>\...`), Rechner- oder Servernamen aus dem eigenen Netz
   - Laufzeitdaten (Datenbanken, Statistiken, Konfigurationsdateien mit persönlichen Einstellungen)
   - Persönliche Notizen und Arbeitslisten (z. B. `next-steps.md`), sofern nicht ausdrücklich gewünscht
3. Beispiele, Tests und Dokumentation nur mit neutralen Platzhaltern (`user@example.com`, `Max Mustermann`, `Projekt A`).
4. Bei Fund: betroffene Datei nicht stagen bzw. den Inhalt anonymisieren; dauerhaft lokale Dateien in `.gitignore` aufnehmen.
5. Im Zweifel nicht committen, sondern beim Benutzer nachfragen.
