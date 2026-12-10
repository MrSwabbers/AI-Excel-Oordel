# Excel Sorteren

Native Windows-app in Python/CustomTkinter om `.xlsx`-bestanden volgens een vaste systeem-prompt te herorganiseren. Het volledige bestand wordt lokaal verwerkt; alleen de kolomnamen en het ingestelde aantal eerste gegevensrijen worden naar de gekozen provider gestuurd. Ook Ollama op de eigen computer wordt ondersteund.

## Instellen

1. Installeer Python 3.11 of nieuwer.
2. Maak in deze map een `.env` aan op basis van `.env.example`.
3. Vul de API-key, basis-URL en model- of deploymentnaam van je provider in. De app ondersteunt OpenAI, Azure OpenAI, Mistral en Ollama; je kunt de waarden ook in de app aanpassen.
4. Open PowerShell in deze map en voer uit:

   ```powershell
   py -m venv .venv
   .\.venv\Scripts\python.exe -m pip install -r requirements.txt
   .\.venv\Scripts\python.exe main.py
   ```

De API-key kan ook rechtstreeks in de app worden ingevuld en wordt niet opgeslagen. `.env` hoort naast `main.py` te staan, of naast `main.exe` wanneer de app is gebouwd.

### Automatische invoer in Excel

Opslaan met de knoppen **Toevoegen aan Bedrijven** en **Toevoegen aan Contactmomenten** maakt een macro-enabled `.xlsm`-bestand. Sta dit eenmalig toe in Excel via **Bestand > Opties > Vertrouwenscentrum > Instellingen voor het Vertrouwenscentrum > Instellingen voor macro's > Toegang tot het VBA-projectobjectmodel vertrouwen**. De bron mag gewoon een `.xlsx` zijn; alleen de uitvoer met automatische invoer wordt `.xlsm`.

### Ollama

Installeer Ollama en download eerst een model, bijvoorbeeld met `ollama pull llama3.2`. Kies daarna **Ollama (lokaal)** in de app en gebruik de standaard-URL `http://localhost:11434/v1` met de modelnaam die je hebt gedownload. Een API-key is voor de lokale Ollama-server niet nodig. De app accepteert onversleutelde HTTP alleen voor een Ollama-server op localhost; een extern endpoint moet HTTPS gebruiken.

Het veld **Voorbeeldrijen als context** bepaalt hoeveel beginrijen naar het model worden gestuurd. Stel een waarde tussen 0 en 1000 in (standaard 3); 0 stuurt alleen de kolomnamen. Het daadwerkelijke aantal rijen wordt bovendien beperkt tot het aantal rijen in het bestand.

Bij veel kolommen worden de kolomnamen één keer meegestuurd en bevatten de contextregels alleen niet-lege cellen. AI-code wordt gestreamd; tijdens het genereren toont de statusbalk het aantal ontvangen tekens. De aanvraag-timeout is 10 minuten. De AI krijgt één generatiepoging met `max_tokens=4096`; Ollama gebruikt daarnaast `num_ctx=16384`. De stream wordt afgebroken als dezelfde 300 tekens vier keer achter elkaar worden herhaald.

## Windows-executable bouwen

Voer `build.bat` uit vanuit Verkenner of PowerShell. De standalone executable verschijnt als `dist\main.exe`. Kopieer desgewenst ook je `.env` naast de `.exe`; deel die nooit.

## Privacy en code-uitvoering

De app verstuurt nooit het volledige werkblad. Voor iedere verwerking vraagt de app toestemming om de kolomnamen en het ingestelde aantal voorbeeldrijen naar de gekozen provider/server te sturen. Cloud-API's vereisen HTTPS; HTTP is alleen toegestaan voor Ollama op localhost. Met de standaard Ollama-configuratie blijft de verwerking van context op je eigen computer. Zero Data Retention, EU-verwerking en het niet gebruiken van data voor modeltraining zijn bij externe providers afhankelijk van de provider, het account/deployment en de toepasselijke overeenkomst; controleer die instellingen zelf.

De AI genereert alleen een compacte `extract_tables(df)`-functie die lokaal in een beperkte omgeving de zes DataFrames voorbereidt. De app bouwt daarna zelf deterministisch de 13 Excel 2.0-tabbladen, tabellen, formulieren, formules, keuzelijsten, validaties en opmaak; AI-code kan geen werkbladen wijzigen of bestanden opslaan. De verwerking gebruikt altijd de vaste systeem-prompt; de gebruiker hoeft geen aanvullende verwerkingsinstructie op te geven. De tabbladen **Voeg een nieuw bedrijf toe** en **Registreer contactmoment** bevatten knoppen om invoer automatisch aan de opslagtabel toe te voegen. Onveilige imports, bestands-/netwerkacties en niet-toegestane Python-constructies worden geweigerd. Er zijn geen automatische herstelpogingen; fouten in de gegenereerde functie worden direct gemeld en afgekapt output wordt expliciet gemeld. Dit is geen vervanging voor het controleren van de getoonde functie of voor een OS-level sandbox.
