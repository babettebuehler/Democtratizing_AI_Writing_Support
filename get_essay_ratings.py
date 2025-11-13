# %%
import pandas as pd
from openai import OpenAI
import json
from tqdm import tqdm
# %%
with open('../openai_api_key.txt', 'r') as file:
    api_key = file.read().strip()
    client = OpenAI(api_key=api_key)

# %%
file_path = 'subsets/Rezension.xlsx'
df = pd.read_excel(file_path, index_col=0)

# %%
year_age = {
    1: '6',
    2: '7',
    3: '8',
    4: '9',
    5: '10',
    6: '11',
    7: '12',
    8: '13',
    9: '14',
    10: '15',
    11: '16',
    12: '17',
    13: '18',
}

# %%
criteria = {
    "Geschichte": {
        "1": "Die Überschrift erzeugt Spannung und ist passend gewählt.",
        "2": "Die Einleitung ist interessant gestaltet und baut den Spannungsbogen auf.",
        "3": "Der Hauptteil baut den Spannungsbogen überzeugend und geschickt aus und enthält einen Wendepunkt.",
        "4": "Der Schluss rundet die Geschichte ab und beendet alle Erzählstränge.",
        "5": "Die Wortwahl ist anschaulich und es werden sprachliche Bilder / schildernde Elemente verwendet.",
        "6": "Wörtliche Rede und innerer Monolog werden zielführend eingebaut.",
        "7": "Die Handlung ist ohne logische Brüche aufgebaut.",
        "8": "Der Ausdruck und Satzbau sind abwechslungsreich und überzeugend.",
        "9": "Die Rechtschreibung und Zeichensetzung sind sicher.",
        "0": "Insgesamt ist die Arbeit..."
    },
    "Essay": {
        "1": "Die Überschrift erzeugt Neugier und ist passend gewählt.",
        "2": "Die Einleitung  enthält einen pointierten Einstieg (Anekdote, provokante These, Frage o. Ä.), der Thema und persönliche Motivation klärt und den gedanklichen Rahmen absteckt.",
        "3": "Der Hauptteil enthält einen erkennbaren „roten Faden“: Reflexion, Beispiele, Vergleiche, kleine Exkurse oder Gedankenexperimente vertiefen die These.",
        "4": "Der Schluss enthält ein pointiertes Fazit, das die Leitgedanken bündelt und gibt eine offene, weit­er­führende Perspektive (Ausblick, Frage, Appell).",
        "5": "Die Wortwahl ist anschaulich und es werden sprachliche Bilder / beschreibende Elemente verwendet.",
        "6": "Der Text enthält Wechsel zwischen Argumentation und narrativ-beschreibenden Passagen und es erfolgt ein gezielter Einsatz rhetorischer Mittel (z. B. rhetorische Fragen, Antithesen).",
        "7": "Der Gedankengang des Textes ist stingent und nachvollziebar aufgebaut.",
        "8": "Der Ausdruck und die Satzstruktur sind abwechslungsreich und überzeugend.",
        "9": "Die Rechtschreibung und Zeichensetzung sind sicher.",
        "0": "Insgesamt ist die Arbeit..."
    },
    "Bericht": {
        "1": "Der Text enthält eine passende und ansprechende Überschrift.",
        "2": "Die Einleitung führt knapp zum Thema hin und weckt Interesse.",
        "3": "Der Hauptteil enthält alle wichtigen Informationen und diese werden richtig dargestellt und zeitlich richtig angeordnet.",
        "4": "Der Schluss rundet den Text ab.",
        "5": "Die Informationen aus den Materialien in eigenen Worten wiedergegeben.",
        "6": "Der Text verwendet sachliche Sprache.",
        "7": "Die einzelnen Informationen sind zielführend miteinander verknüpft.",
        "8": "Der Ausdruck und die Satzstruktur sind abwechslungsreich und überzeugend.",
        "9": "Die Rechtschreibung und Zeichensetzung sind sicher.",
        "0": "Insgesamt ist die Arbeit..."
    },
    "Erörterung": {
        "1": "Die Überschrift deutet die argumentative Position an und weckt Interesse.",
        "2": "Die Einleitung führt knapp zum Thema, formuliert die Fragestellung / These und skizziert den Argumentationsaufbau.",
        "3": "Der Hauptteil hat eine klar erkennbare Argumentationsstruktur, enthält eine Darstellung der Gegenposition und jedes Argument wird mit geeigneten Belegen untermauert.",
        "4": "Der Schluss enthält eine Zusammenfassung der stärksten Argumente, eine Schlussfolgerung bzw. eine begründete Stellungnahme.",
        "5": "Die Wortwahl enthält sachlich-präzise und treffende Fach- bzw. Themenbegriffe und wirkungsvolle Verbindungswörter (z. B. zudem, hingegen, folglich) zur Verdeutlichung von Beziehungs- und Denkstrukturen.",
        "6": "Der Text verwendet sachliche Sprache und zeigt eine durchgehende Absatzlogik (ein Argument pro Absatz).",
        "7": "Alle Argumente sind logisch schlüssig, in sinnvoller Reihenfolge angeordnet (vom schwächsten zum stärksten Argument oder dialektische Stufenfolge).",
        "8": "Der Ausdruck und die Satzstruktur sind abwechslungsreich und überzeugend.",
        "9": "Die Rechtschreibung und Zeichensetzung sind sicher.",
        "0": "Insgesamt ist die Arbeit..."
    },
    "Inhaltsangabe": {
        "1": "Die Überschrift nennt Werk, Autor und die Textsorte „Inhaltsangabe“.",
        "2": "In der Einleitung werden Autor, Titel, Textsorte, Erscheinungsjahr und Thema werden genannt.",
        "3": "Der Hauptteil enthält eine vollständige, sachliche Wiedergabe des Inhalts im Präsens und in logischer Reihenfolge.",
        "4": "Der Schluss fasst den Inhalt kurz zusammen und rundet den Text ab.",
        "5": "Der Inhalt wird in eigenen Worten wiedergegeben.",
        "6": "Der Text verwendet neutrale und sachliche Sprache ohne Wertung.",
        "7": "Die Inhaltsschritte folgt der Originalstruktur.",
        "8": "Der Ausdruck und die Satzstruktur sind sachlich knapp und flüssig.",
        "9": "Die Rechtschreibung und Zeichensetzung sind sicher.",
        "0": "Insgesamt ist die Arbeit..."
    },
    "Sachtextanalyse": {
        "1": "Die Überschrift ist passend gewählt und  benennt klar den Sachtext.",
        "2": "Die Einleitung stellt Autor, Titel, Quelle, Thema und Intention des Sachtexts knapp vor.",
        "3": "Der Hauptteil analysiert und belegt den Aufbau, Argumentationsgang und sprachliche Mittel des Sachtextes.",
        "4": "Der Schluss bündelt zentrale Ergebnisse und zieht ein Fazit.",
        "5": "Der Inhalt wird in eigenen Worten wiedergegeben und Fachsprache wird präzise und korrekt eingesetzt.",
        "6": "Der Text verwendet sachliche Sprache im Präsens.",
        "7": "Die Analyse folgt rotem Faden und Teilaspekte bauen logisch aufeinander auf.",
        "8": "Die Satzstruktur ist klar und abwechslungsreich und es werden präzise Formulierungen verwendet.",
        "9": "Die Rechtschreibung und Zeichensetzung sind sicher.",
        "0": "Insgesamt ist die Arbeit..."
    },
    "Gedichtsanalyse": {
        "1": "Die Überschrift ist passend gewählt und nennt Gedicht und Autor.",
        "2": "Die Einleitung kontextualisiert das Gedicht und formuliert eine Deutungshypothese.",
        "3": "Der Hauptteil enthält eine Form-, Inhalts- und Sprach­analyse (Bilder, Metrum, Klang) des Gedichts mit Belegen.",
        "4": "Im Schluss werden wesentliche Deutungen zusammengeführt, und die Frage aus der Einleitung beantwortet.",
        "5": "Es wird ein analytisch präziser, angemessener literatur­wissenschaftlicher Wortschatz verwendet.",
        "6": "Wörtliche und Indirekte Zitate sind korrekt integriert.",
        "7": "Die Gedichtinterpretation entwickelt sich schlüssig vom Detail zum Gesamtbild.",
        "8": "Fachlich präzise, Satzgefüge und sachliche Sprache unterstützen Argumentation.",
        "9": "Die Rechtschreibung und Zeichensetzung sind sicher.",
        "0": "Insgesamt ist die Arbeit..."
    },
    "Kurzgeschichte": {
        "1": "Die Überschrift erzeugt Spannung und ist passend gewählt.",
        "2": "Die Einleitung führt direkt in die Handlung ein und schafft Interesse.",
        "3": "Der Hauptteil baut die Spannung überzeugend auf und enthält einen Wendepunkt.",
        "4": "Der Schluss löst Handlung folgerichtig auf oder bleibt bewusst offen.",
        "5": "Die Wortwahl ist anschaulich und es werden sprachliche Bilder / beschreibende Elemente verwendet.",
        "6": "Wörtliche Rede und innere Monologe werden gezielt eingesetzt.",
        "7": "Die Handlung ist ohne logische Brüche aufgebaut.",
        "8": "Der Ausdruck und die Satzstruktur sind abwechslungsreich und überzeugend.",
        "9": "Die Rechtschreibung und Zeichensetzung sind sicher.",
        "0": "Insgesamt ist die Arbeit...",
    },
    "Szenenanalyse": {
        "1": "Die Überschrift ist sachlich und benennt Werk, Szene und gegebenenfalls den Analysefokus.",
        "2": "Die Einleitung stellt Autor, Titel, Szene, Position im Werk und ggf. historische Einordnung prägnant dar.",
        "3": "Der Hauptteil analysiert die Szene inhaltlich und formal; Aufbau, Figurenverhalten, Sprache und Bedeutung werden differenziert behandelt.",
        "4": "Der Schluss fasst die zentralen Analyseergebnisse knapp zusammen und reflektiert die Bedeutung der Szene im Gesamtwerk.",
        "5": "Die Wortwahl ist sachlich und präzise; literaturwissenschaftliche Begriffe werden korrekt eingesetzt.",
        "6": "Der Stil ist analytisch und durchgehend kohärent; Fachsprache wird durchgängig sicher verwendet.",
        "7": "Die Analyse folgt einer klaren Struktur und ist logisch aufgebaut; Bezüge zur Szene und zum Werk sind stimmig.",
        "8": "Der Ausdruck ist präzise, der Satzbau variiert und unterstützt das Verständnis.",
        "9": "Die Rechtschreibung und Zeichensetzung sind sicher.",
        "0": "Insgesamt ist die Arbeit...",
    },
    "Rezension": {
        "1": "Die Überschrift weckt Interesse und deutet die Bewertung oder das behandelte Werk an.",
        "2": "Die Einleitung führt in das Thema ein und benennt zentrale Informationen wie Titel, Autor, Thema und Genre.",
        "3": "Der Hauptteil fasst die wesentlichen Inhalte des Werks zusammen und liefert eine strukturierte, argumentativ fundierte Bewertung.",
        "4": "Der Schluss zieht ein schlüssiges Fazit, reflektiert das Gesamturteil und gibt ggf. eine Empfehlung.",
        "5": "Die Wortwahl ist differenziert und passend zur Bewertung; Fachbegriffe werden korrekt verwendet.",
        "6": "Der Sprachstil ist sachlich-analytisch und zeigt eine reflektierte Auseinandersetzung mit dem Werk.",
        "7": "Die Argumentation ist nachvollziehbar aufgebaut und logisch gegliedert.",
        "8": "Die Sprache ist präzise, abwechslungsreich und stilistisch sicher formuliert.",
        "9": "Die Rechtschreibung und Zeichensetzung sind sicher.",
        "0": "Insgesamt ist die Arbeit...",
    }
}

# %%
prompt = "You are a teacher. Analyse the essay written by a {age}-years old child according to the given criteria. " + \
        "Return a scalar number from 1 to 6 for each criteria. 1 means the criteria is not fulfilled at all, 6 means it is completely accomplished. " + \
        "Return only a JSON. ## Criteria = {criteria}; ## Essay = {text}; ## Rating =" 

# %%
def call_gpt(prompt, engine="o1"):
    completion = client.chat.completions.create(
        model=engine,
        messages=[
            {"role": "user", "content": prompt}
        ]
    )    
    return completion.choices[0].message.content

# %%
f0, f1, f2, f3, f4, f5, f6, f7, f8, f9 = [], [], [], [], [], [], [], [], [], []
for index, essay in tqdm(df.iterrows(), total=df.shape[0]):
    try:
        response = call_gpt(prompt.format(criteria=criteria[essay['essay_category']], text=essay['title'] + '\n' + essay['essay_text'], age=year_age[essay['study_year']]))
        res = json.loads(response)
        f0.append(res['0'])
        f1.append(res['1'])
        f2.append(res['2'])
        f3.append(res['3'])
        f4.append(res['4'])
        f5.append(res['5'])
        f6.append(res['6'])
        f7.append(res['7'])
        f8.append(res['8'])
        f9.append(res['9'])
    except Exception as e:
        print("Error in essay: " + str(index))
        print(e)
        f0.append(None)
        f1.append(None)
        f2.append(None)
        f3.append(None)
        f4.append(None)
        f5.append(None)
        f6.append(None)
        f7.append(None)
        f8.append(None)
        f9.append(None)

df['f0'] = f0
df['f1'] = f1
df['f2'] = f2
df['f3'] = f3
df['f4'] = f4
df['f5'] = f5
df['f6'] = f6
df['f7'] = f7
df['f8'] = f8
df['f9'] = f9


# %%
df.to_excel(file_path, index=True)# %%



