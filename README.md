# Excel controleren

Native Windows-app in Python/CustomTkinter om Excel-bestanden lokaal te controleren en een adviesrapport te maken. De controle past niets aan in het bronbestand en verstuurt geen gegevens naar een AI-provider.

## Controles

De app controleert alle werkbladen op:

- mogelijke lege waarden in gedeeltelijk ingevulde kolommen;
- dubbele kolomnamen en volledig dubbele gegevensrijen;
- waarden die niet op een e-mailadres lijken in kolommen met `e-mail` of `email` in de naam;
- niet-herkende tekstdatums in kolommen met `datum` of `date` in de naam;
- zichtbare Excel-foutwaarden, zoals `#REF!` en `#DIV/0!`;
- lege werkbladen.

Elke bevinding toont het werkblad, voorbeeldcellen, de mogelijke fout en een advies. Je kunt de resultaten opslaan als een apart `.xlsx`-adviesrapport met daarnaast een overzicht van de werkbladen. De oorspronkelijke `.xlsx` of `.xlsm` blijft ongewijzigd.

Dit zijn signalen om te controleren, geen bewijs dat een cel fout is. De scan kent je bedrijfsregels niet, evalueert formules niet zelf en controleert alleen datums wanneer de kolomnaam `datum` of `date` bevat. Controleer daarom de adviezen voordat je gegevens wijzigt.

## Instellen

1. Installeer Python 3.11 of nieuwer.
2. Open PowerShell in deze map en voer uit:

   ```powershell
   py -m venv .venv
   .\.venv\Scripts\python.exe -m pip install -r requirements.txt
   .\.venv\Scripts\python.exe -m pip install customtkinter pyinstaller
   .\.venv\Scripts\python.exe main.py
   ```

Kies in de app een `.xlsx`- of `.xlsm`-bestand, klik op **Controleer bestand** en bekijk de bevindingen. Gebruik **Adviesrapport opslaan...** om een apart rapport te bewaren.

## Webapp starten

Na het installeren van de dependencies:

```powershell
.\.venv\Scripts\python.exe app.py
```

Open daarna `http://127.0.0.1:5000`. Upload een `.xlsx`- of `.xlsm`-bestand via de webpagina en download het adviesrapport als Excel-bestand.

## Deployen op Railway

1. Maak een nieuw project in Railway en kies **Deploy from GitHub repo**.
2. Selecteer deze repository. Railway gebruikt `railway.toml` en start de Flask-app met Gunicorn.
3. Voeg geen API-key toe voor de normale Excelcontrole; uploads worden in Railway tijdelijk verwerkt en blijven niet in het bronbestand staan.
4. Open na de deployment de gegenereerde Railway-domein-URL. De healthcheck staat op `/health`.

Lokale ontwikkeling met Gunicorn:

```powershell
gunicorn app:app --bind 0.0.0.0:5000 --workers 1 --timeout 120
```

## Windows-executable bouwen

Voer `build.bat` uit vanuit Verkenner of PowerShell. De standalone executable verschijnt als `dist\main.exe`.
