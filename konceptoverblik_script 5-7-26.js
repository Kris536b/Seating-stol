const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType, LevelFormat
} = require('docx');
const fs = require('fs');

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };
const accentBlue = "1F5C8B";
const lightBlue = "D6E4F0";
const lightGreen = "D9EAD3";
const lightOrange = "FCE5CD";
const lightGray = "F3F3F3";
const lightRed = "FDE8E8";

const h1 = t => new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 320, after: 120 }, children: [new TextRun({ text: t, bold: true, size: 32, color: accentBlue, font: "Arial" })] });
const h2 = t => new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 240, after: 80 }, children: [new TextRun({ text: t, bold: true, size: 26, color: "2C3E50", font: "Arial" })] });
const h3 = t => new Paragraph({ spacing: { before: 160, after: 60 }, children: [new TextRun({ text: t, bold: true, size: 22, color: "444444", font: "Arial" })] });
const p = (t, italic=false, color="222222") => new Paragraph({ spacing: { before: 60, after: 60 }, children: [new TextRun({ text: t, size: 22, font: "Arial", italic, color })] });
const bullet = t => new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { before: 40, after: 40 }, children: [new TextRun({ text: t, size: 22, font: "Arial" })] });
const spacer = () => new Paragraph({ spacing: { before: 60, after: 60 }, children: [] });
const divider = () => new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: accentBlue, space: 1 } }, spacing: { before: 120, after: 120 }, children: [] });

const colorBox = (rows, fill) => new Table({
  width: { size: 9360, type: WidthType.DXA }, columnWidths: [9360],
  rows: rows.map(row => new TableRow({ children: [new TableCell({
    borders: noBorders, width: { size: 9360, type: WidthType.DXA },
    shading: { fill, type: ShadingType.CLEAR },
    margins: { top: 120, bottom: 120, left: 160, right: 160 },
    children: [row]
  })] }))
});

const tbl = (rows, colWidths, hFill) => new Table({
  width: { size: 9360, type: WidthType.DXA }, columnWidths: colWidths,
  rows: rows.map((row, ri) => new TableRow({ children: row.map((cell, ci) => new TableCell({
    borders, width: { size: colWidths[ci], type: WidthType.DXA },
    shading: { fill: ri===0 ? hFill : (ri%2===0 ? lightGray : "FFFFFF"), type: ShadingType.CLEAR },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    children: [new Paragraph({ children: [new TextRun({ text: cell, size: 20, font: "Arial", bold: ri===0, color: ri===0 ? "FFFFFF" : "222222" })] })]
  })) }))
});

const doc = new Document({
  numbering: { config: [{ reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }] },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 32, bold: true, font: "Arial", color: accentBlue }, paragraph: { spacing: { before: 320, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 26, bold: true, font: "Arial", color: "2C3E50" }, paragraph: { spacing: { before: 240, after: 80 }, outlineLevel: 1 } }
    ]
  },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
  children: [

    // TITEL
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Modulopbygget Seating-Stol", bold: true, size: 48, font: "Arial", color: accentBlue })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Struktureret Konceptoverblik", size: 30, font: "Arial", color: "555555" })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Idébeskrivelse \u2022 Klinisk teori \u2022 Konkurrentanalyse \u2022 Prototypering \u2022 CAD (Fusion 360)", size: 20, font: "Arial", italic: true, color: "777777" })] }),
    divider(),

    // 1. FORMÅL
    h1("1. Projektets overordnede form\u00E5l"),
    p("Stolen skal fungere som et aktivt seating-system \u2013 ikke blot et passivt m\u00F8bel \u2013 der:"),
    bullet("Reducerer mekanisk v\u00E6vsbelastning (tryk og shear)"),
    bullet("Fremmer spontan bev\u00E6gelse og aktiv repositionering"),
    bullet("Underst\u00F8tter funktionelle aktiviteter (spisning, socialisering, sm\u00E5sysler)"),
    bullet("Kan tilpasses individuelt til den enkelte brugers anatomi og funktionsniveau"),
    spacer(),
    colorBox([p("Kernestrategi mod tryks\u00E5r: Optimal trykfordeling + reduktion af shear \u2192 opn\u00E5s ved individuel tilpasning af mekaniske randbetingelser.")], lightBlue),
    spacer(), divider(),

    // 2. MÅLGRUPPE
    h1("2. M\u00E5lgruppe \u2013 afgr\u00E6nsning"),
    h2("2.1 Prim\u00E6r m\u00E5lgruppe"),
    colorBox([p("\u00C6ldre borgere med nedsat mobilitet, som sidder mange timer dagligt og har moderat til h\u00F8j risiko for tryks\u00E5r.", false, accentBlue)], lightBlue),
    spacer(),
    bullet("Alder: typisk 70+  \u2022  Sidder >6\u20138 timer dagligt"),
    bullet("Begr\u00E6nset men ikke oph\u00E6vet mobilitet \u2013 kan i nogen grad repositionere sig selv"),
    bullet("Har behov for st\u00F8tte til bev\u00E6gelse og har begyndende eller potentiel trykproblematik"),
    spacer(),
    colorBox([p("Afgr\u00E6nsning: Stolen er IKKE m\u00E5lrettet fuldt immobile brugere der kr\u00E6ver lift. Til disse er MakeRehab Komfort Zone eller Seating Matters Phoenix mere velegnede.")], lightRed),
    spacer(),
    h2("2.2 Sekund\u00E6re m\u00E5lgrupper (fravalgt)"),
    tbl([
      ["Gruppe","Relevans","Begr\u00E6ndelse for fravalg"],
      ["Plejehjem med lav funktion","H\u00F8j tryks\u00E5rsrisiko","Kr\u00E6ver fuldt kliniske l\u00F8sninger \u2013 aktiv repositionering mindre relevant"],
      ["Apopleksipatienter i rehab","Relevant ift. funktion og asymmetri","Sn\u00E6ver og specialiseret m\u00E5lgruppe"],
      ["Rygmarvsskadede","Meget h\u00F8j risiko","Kr\u00E6ver avancerede speciall\u00F8sninger"]
    ], [2600,2800,3960], accentBlue),
    spacer(),
    h2("2.3 Anvendelsesmilj\u00F8er"),
    tbl([
      ["Milj\u00F8","Brugerprofil","Relevans for stolen"],
      ["Plejehjem","Borgere med varigt nedsat funktionsevne, lang siddetid","H\u00F8j brugerudskiftning \u2192 fleksibel tilpasning er n\u00F8glefordel"],
      ["MTO (midlertidigt tr\u00E6ningsophold)","Borgere efter indl\u00E6ggelse, 2\u20136 uger, stigende funktion","H\u00F8j udskiftning og variation \u2192 hurtig individuel tilpasning afg\u00F8rende"],
      ["MPO (midlertidigt pleje-/vurderingsophold)","Midlertidigt h\u00F8jt plejeniveau, kortere ophold","\u00C9n stol til mange \u2013 maksimal justerbarhed afg\u00F8rende"],
      ["Eget hjem (via bevilling)","Borgere med hj\u00E6lp og nedsat mobilitet","Skal v\u00E6re hjemmeegnet \u00E6stetisk og praktisk"]
    ], [2400,3200,3760], accentBlue),
    spacer(),
    h2("2.4 Forretningsmæssig m\u00E5lgruppe"),
    tbl([
      ["Segment","Prim\u00E6r kunde","V\u00E6rditilbud"],
      ["B2G (prim\u00E6rt)","Kommuner via hj\u00E6lpemiddelcentre","Forebygger tryks\u00E5r, \u00F8ger funktionsevne, \u00E9n stol til mange borgere"],
      ["B2C (sekund\u00E6rt)","Borgere og p\u00E5r\u00F8rende","Komfort, smerteforebyggelse, l\u00E6ngere i eget hjem"]
    ], [2000,3000,4360], accentBlue),
    spacer(),
    h2("2.5 B2G-argumentation: to-niveau strategien"),
    tbl([
      ["Argument","Indhold"],
      ["1: Reduceret faglig belastning i drift","Plejepersonale justerer s\u00E6deh\u00F8jde og arml\u00E6n p\u00E5 1\u20135 min uden v\u00E6rkt\u00F8j"],
      ["2: Klinisk dybde n\u00E5r det kr\u00E6ves","Terapeut foretager fuld biomekanisk indstilling (20\u201330 min) der l\u00E5ses. Dokumenterbar ift. serviceloven og tilsynskrav."],
      ["3: \u00C9n stol til mange borgere","D\u00E6kker bredt antropometrisk spektrum \u2013 reducerer lagerbehov og indkøbsomkostninger"]
    ], [3000,6360], accentBlue),
    spacer(),
    h2("2.6 Kursusvirksomhed som forretningsben"),
    tbl([
      ["Kursustype","M\u00E5lgruppe","Forretningsmodel"],
      ["Siddestilling og trykaflastning (grundkursus)","Plejepersonale, SSH, SSA","Gratis ved stolekøb eller betalt mersalg"],
      ["Indstilling af stolen (produktkursus)","Terapeuter, koordinatorer","Inkluderet ved k\u00F8b eller abonnement"],
      ["Biomekanik og klinisk seating (fordybelse)","Ergo- og fysioterapeuter","Betalt kursus med kursusbevis"]
    ], [3000,2800,3560], accentBlue),
    spacer(), divider(),

    // 3. MARKEDSPOSITION
    h1("3. Markedsposition og differentiering"),
    tbl([
      ["Kategori","Eksempel","Fordele","Begr\u00E6nsninger"],
      ["Alm. l\u00E6nestol","IKEA Strandmon","Billig","One-size, ingen tilpasning, ikke trykaflastende"],
      ["Otiumstol m. lift","S\u00F8r\u00F8 Hvilestol","Katapults\u00E6de","Maks 2 st\u00F8rrelser, ingen individuel tilpasning"],
      ["Klinisk siddesystem","MakeRehab Komfort Zone","Fuld justerbarhed, trykaflastende","Kr\u00E6ver lift, ikke til eget hjem"],
      ["Hybrid","Medema FitForm 576","Tilt, trykaflastning","Ikke justerbar bredde, ikke forbrugerm\u00E5lrettet"],
      ["DIN STOL","Modulopbygget seating-stol","Fuld tilpasning, klinisk t\u00E6nkt, hjemmeegnet","Under udvikling"]
    ], [1560,1560,2520,3720], accentBlue),
    spacer(), divider(),

    // 4. DESIGNBESLUTNINGER
    h1("4. Centrale designbeslutninger"),
    h2("4.1 Justeringsparametre og prioritering"),
    tbl([
      ["Prioritet","Funktion","Klinisk begrundelse","Status (V2)"],
      ["1","H\u00F8jdejustering","Fundament for kn\u00E6-/hoftevinkel og trykfordeling","Implementeret \u2714"],
      ["2","S\u00E6dedybdejustering","L\u00E5rst\u00F8tte og risiko for knæhaseshear","Implementeret \u2714"],
      ["3","S\u00E6debredde","Hofteposition, balance og armst\u00F8tte","Implementeret \u2714"],
      ["4","Rygbredde (top og bund)","Spinal alignment, plads til scapulae og brede skuldre","Implementeret \u2714"],
      ["5","Rygvinkel (l\u00E5ses af ekspert)","Shear-forebyggelse, posterior pelvic tilt","Illustreret som drejeled \u2013 mekanik udskydes"],
      ["6","Arml\u00E6nsh\u00F8jde","Albueunderst\u00F8ttelse og repositionering","Implementeret (teleskop) \u2714"],
      ["7","Tilt-in-space","Passiv repositionering og komfort","Fremtidig fase"]
    ], [800,2000,3160,3400], accentBlue),
    spacer(),
    h2("4.2 Siddepudekonceptet"),
    colorBox([p("Beslutning: Stolen producerer IKKE sin egen pude. S\u00E6depladen konstrueres til eksisterende trykaflastende puder (velcro/antiskrid). Puden v\u00E6lges individuelt ud fra brugerens behov.")], lightBlue),
    spacer(),
    tbl([
      ["Pudetype","Egenskaber","Relevant til"],
      ["Skumpude (h\u00F8j densitet)","God immersion og envelopment","De fleste brugere, god som standard"],
      ["Viskos-elastisk pude","Temperatur- og trykf\u00F8lsom","Moderat tryks\u00E5rsrisiko"],
      ["ROHO luftpude","Dynamisk trykaflastning","H\u00F8j risiko, fugtf\u00F8lsomme brugere"],
      ["Hybridpude","Kombinerer immersion og dynamik","Sammensat behov"]
    ], [2340,3680,3340], accentBlue),
    spacer(), divider(),

    // 5. KRAVSPECIFIKATION
    h1("5. Kravspecifikation \u2013 MTO-scenarie"),
    h2("5.1 To-niveau justeringsstrategi"),
    tbl([
      ["Niveau","Hvem","Tid","Hvilke justeringer","Krav til mekanisme"],
      ["Daglig justering","Plejepersonale","1\u20135 min","H\u00F8jde, arml\u00E6n","Uden v\u00E6rkt\u00F8j, intuitiv"],
      ["Fuld tilpasning","Terapeut","20\u201330 min","Alle parametre inkl. rygvinkel","H\u00F8j pr\u00E6cision, l\u00E5ses af ekspert"]
    ], [2000,1600,1000,2360,2400], accentBlue),
    spacer(),
    h2("5.2 Kritiske designkrav"),
    tbl([
      ["Krav","Designimplikation","Prioritet"],
      ["Antropometrisk sp\u00E6ndvidde","Justerbar h\u00F8jde, dybde, bredde, arml\u00E6n og ryg","H\u00F8jest"],
      ["Stabilitet ved forflytning","Bred base, lavt tyngdepunkt, robust konstruktion","H\u00F8jest"],
      ["Trykfordeling","Geometri-fokus i prototypefase","H\u00F8j"],
      ["Aktiv repositionering","Undg\u00E5 l\u00E5ste positioner, lav modstand","H\u00F8j"],
      ["Justerbarhed \u2013 drift","F\u00E5 enkle og lettilg\u00E6ngelige mekanismer","H\u00F8j"],
      ["Justerbarhed \u2013 terapeut","Flere parametre, stabil konstruktion prioriteres","Middel"]
    ], [2600,4460,1300], accentBlue),
    spacer(),
    h2("5.3 Afgr\u00E6nsning i prototypefase"),
    colorBox([
      p("F\u00F8lgende prioriteres IKKE i de tidlige prototyper:"),
      p("\u00C6stetik \u2022 Detaljeret materialevalg \u2022 Polstring \u2022 Elektroniske funktioner \u2022 Siddepude"),
      p("Fokus: mekanik, justerbarhed og geometri.", true)
    ], lightRed),
    spacer(), divider(),

    // 6. CAD OG PROTOTYPE
    h1("6. CAD-udvikling og prototypering (Fusion 360)"),
    p("Fusion 360 valgt som CAD-platform fremfor Blender \u2013 muligg\u00F8r 3D-print og parametrisk modellering. To iterationer er gennemf\u00F8rt."),
    spacer(),

    h2("6.1 Prototype V1 \u2013 proof of concept for h\u00F8jdejustering"),
    tbl([
      ["Komponent","M\u00E5l og opbygning","Funktion"],
      ["Bund ben","200 mm r\u00F8r, \u00F820/18 mm. Fod i bunden. 1 hul til teleskopjustering.","B\u00E6rende s\u00F8jle. S\u00E6demodullets r\u00F8r (\u00F817 mm) glider ned."],
      ["Bund tværstiver","400 mm r\u00F8r, \u00F820/18 mm. Flush-udsk\u00E6ringer i enderne.","Lateral og sagittal afstivning i to niveauer."],
      ["S\u00E6demodul v1","S\u00E6deben med 8 huller (20 mm afstand) \u2192 140 mm justeringsomr\u00E5de. Flad s\u00E6deplade 500\u00D7500 mm.","H\u00F8jdejusterbar taburet som proof of concept."],
      ["S\u00E6demodul v2","Dybdeskinner (r\u00F8d) i bundr\u00F8r (bl\u00E5). Breddeskinner (gr\u00F8n) i lateral tværstiver.","Dybde- og breddejustering uafh\u00E6ngigt i sagittal og lateral retning."]
    ], [2000,4000,3360], accentBlue),
    spacer(),
    colorBox([
      p("Vigtigste l\u00E6ring fra V1: \u00C9t hul i bundmodullets ben er tilstr\u00E6kkeligt. Dybdeskinnerne skal underst\u00F8ttes to steder (slots). Minimum 60\u201380 mm overlap p\u00E5 breddeskinner.")
    ], lightBlue),
    spacer(),

    h2("6.2 Prototype V2 \u2013 fuld modulær integration"),
    colorBox([
      p("Overordnet konklusion: Prototype V2 demonstrerer at alle identificerede essentielle terapeutiske justeringsfunktioner kan integreres i \u00E9n modul\u00E6r konstruktion uden indb\u00E6rdes geometriske konflikter.", false, accentBlue),
      p("Projektet er gået fra \u201EKan dette overhovedet lade sig g\u00F8re?\u201F til \u201EHvordan kan konceptet videreudvikles og optimeres?\u201F", true)
    ], lightBlue),
    spacer(),
    h3("Modulær opbygning i V2"),
    tbl([
      ["Modul","Funktion","Designbeslutning"],
      ["Bundmodul","B\u00E6rende platform med h\u00F8jdejustering","4 ben i 400\u00D7400 mm kvadrat. Enklere end V1. Huller til h\u00F8jdejustering b\u00F8r flyttes for lettere adgang."],
      ["S\u00E6deramme","Stolens prim\u00E6re statiske referencepunkt","Underst\u00F8tter s\u00E6demodul, rygkobling og (senere) tiltmekanisme. Sagittale tværstivere flyttet medialt for plads."],
      ["S\u00E6demodul","Dybde- og breddejustering","Hele modulet forskydes ved dybdejustering (kompromis). Best\u00E5r af dybdeskinner, breddeskinner, centralplade og to uafh\u00E6ngige breddeplader."],
      ["Rygkobling","Forbinder s\u00E6deramme og rygl\u00E6n statisk","To firkantede profiler f\u00F8res bagud omkring s\u00E6demodulet. L\u00F8ser geometrisk konflikt. Fortsat usikkerhed om styrke og momentarm."],
      ["Rygramme","Referencepunkt for rygvinkel og -bredde","Inspireret af Rea Azalea. Rygvinkel justeres omkring hofteledsniveau (illustreret som drejeled \u2013 mekanik udskydes til V3)."],
      ["Rygl\u00E6n","Spinal alignment og l\u00E6ndest\u00F8tte","To vertikale rygpinde forbindes af spændbare stropper/polstret betr\u00E6k. Bredde justeres uafh\u00E6ngigt top og bund (scapulae/skuldre)."],
      ["Arml\u00E6n","Repositionering og forflytningsst\u00F8tte","Monteret p\u00E5 s\u00E6demodulets breddeplader \u2013 \u201El\u00E5ner\u201F derved b\u00E5de dybde- og breddejustering. Teleskopisk h\u00F8jdejustering."]
    ], [1800,2400,5160], accentBlue),
    spacer(),

    h3("Designfilosofi opstået under V2"),
    tbl([
      ["Princip","Indhold"],
      ["1: Belastningsveje","Prim\u00E6re belastninger optages af stolens b\u00E6rende struktur"],
      ["2: Genbrug af mekanismer","Eksisterende justeringsmekanismer udnyttes f\u00F8r nye udvikles (arml\u00E6nene er det tydeligste eksempel)"],
      ["3: Statiske referencepunkter","S\u00E6derammen og rygkoblingen som faste ankerpunkter reducerer kompleksiteten markant"],
      ["4: Modul\u00E6r uafh\u00E6ngighed","Moduler b\u00F8r v\u00E6re s\u00E5 uafh\u00E6ngige som muligt for lettere videreudvikling"],
      ["5: Proof of concept f\u00F8rst","Demonstration af konceptet er vigtigere end optimering af detaljer i tidlige prototyper"]
    ], [2800,6560], accentBlue),
    spacer(),

    h3("Hvad V2 har bevist \u2013 og ikke bevist"),
    tbl([
      ["V2 BEVISER \u2714","V2 BEVISER IKKE \u2715"],
      ["Alle essentielle justeringsfunktioner kan integreres i \u00E9n stol","Mekanisk styrke og dimensionering"],
      ["Modul\u00E6r opbygning er en hensigtsmæssig arkitektur","Produktionsmuligheder og materialevalg"],
      ["Geometriske konflikter mellem funktionerne kan l\u00F8ses","Brugervenlighed og klinisk effekt"],
      ["S\u00E6derammen fungerer som stolens prim\u00E6re referencepunkt","Antropometrisk d\u00E6kning af m\u00E5lgruppen"],
      ["Rygkoblingen muligg\u00F8r statisk rygl\u00E6n trods bev\u00E6geligt s\u00E6de","Tilgængelighed og \u00F8konomi"]
    ], [4680,4680], accentBlue),
    spacer(),

    h3("Vigtigste kompromiser i V2"),
    bullet("Hele s\u00E6demodulet forskydes ved s\u00E6dedybdejustering (frem for fast b\u00E6kkenzone med udtrækkelig l\u00E5rst\u00F8tte)"),
    bullet("Rygkoblingen blev n\u00F8dvendig som direkte konsekvens heraf"),
    bullet("Arml\u00E6nene koblet til s\u00E6demodulet fremfor rygrammen (reducerede kompleksitet markant)"),
    bullet("Rygvinkelmekanismen bevidst udskudt til V3"),
    spacer(),

    h3("Tre st\u00F8rste tekniske usikkerheder efter V2"),
    tbl([
      ["Usikkerhed","Beskrivelse","Afklares i"],
      ["1. Rygkoblingens styrke","Stor momentarm kan give utilstr\u00E6kkelig stivhed under belastning","V3 \u2013 mekanisk beregning"],
      ["2. Rygvinkelmekanismen","Endelig mekanisk l\u00F8sning for vinkelindstilling omkring hofteledsniveau ikke designet","V3 \u2013 designiteration"],
      ["3. Rygbredde og arml\u00E6n","Mulig konflikt mellem rygpinde og arml\u00E6n ved minimale m\u00E5l","V3 \u2013 geometrisk analyse"]
    ], [1600,4760,3000], accentBlue),
    spacer(), divider(),

    // 7. NÆSTE FASE
    h1("7. N\u00E6ste projektfase \u2013 f\u00F8r Prototype V3"),
    colorBox([
      p("Prototype V3 p\u00E5begyndes ikke umiddelbart. Vidensgrundlaget styrkes f\u00F8rst gennem fem parallelle spor.", false, accentBlue)
    ], lightBlue),
    spacer(),
    tbl([
      ["Spor","Indhold","Form\u00E5l"],
      ["1 \u2013 Evaluering af V2","Systematisk evaluering af hele prototypen","Identificere sv\u00E6gheder og prioritere forbedringer"],
      ["2 \u2013 Antropometri","Kortl\u00E6g relevante kropm\u00E5l og definér realistiske justeringsintervaller","S\u00E6tte konkrete talm\u00E6ssige m\u00E5l for justeringsomr\u00E5der"],
      ["3 \u2013 Designkrav og tekniske risici","Udarbejde egentlig kravspecifikation og risikovurdering","Identificere de vigtigste tekniske risici inden V3"],
      ["4 \u2013 Mekanisk forst\u00E5else","Opbygge grundl\u00E6ggende forst\u00E5else for belastningsveje, momentarme og profiler","Bedre beslutningsgrundlag for konstruktionsvalg"],
      ["5 \u2013 Designhistorik","Samle alle v\u00E6sentlige designbeslutninger med begrundelser og alternativer","Dokumentere projektets \u201Edesign-DNA\u201F"]
    ], [1800,3880,3680], accentBlue),
    spacer(),
    colorBox([
      p("Afsluttende vurdering: Prototype V2 markerer afslutningen p\u00E5 projektets f\u00F8rste egentlige udviklingsfase. Fokus i n\u00E6ste fase er ikke flere CAD-funktioner, men systematisk evaluering, antropometri, designkrav og mekanisk forst\u00E5else \u2013 s\u00E5 V3 bygger p\u00E5 dokumenteret viden frem for antagelser.", true)
    ], lightGreen),
    spacer(), divider(),

    // 8. ÅBNE SPØRGSMÅL
    h1("8. Uafklarede sp\u00F8rgsm\u00E5l"),
    colorBox([p("Konstruktion: Rygkoblingens styrke og momentarm \u2022 Endelig l\u00E5semekanisme for s\u00E6dedybde \u2022 Design af rygvinkelmekanisme")], lightOrange),
    spacer(),
    colorBox([p("Klinisk: Eksakte indstillingskriterier (hvilke m\u00E5l tages p\u00E5 brugeren?) \u2022 Hvem m\u00E5 justere hvad? \u2022 Hvorn\u00E5r er stolen korrekt indstillet?")], lightOrange),
    spacer(),
    colorBox([p("Fejlrobusthed (det sv\u00E6re sp\u00F8rgsm\u00E5l): Hvad sker der, n\u00E5r brugeren sidder forkert? Kan designet kompensere passivt? Dette sp\u00F8rgsm\u00E5l b\u00F8r drive fremtidige designiterationer.")], lightRed),
    spacer(), divider(),

    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 0 }, children: [new TextRun({ text: "Konceptoverblik opdateret efter Prototype V2 \u2022 Opdateres l\u00F8bende i takt med projektets udvikling.", size: 18, font: "Arial", italic: true, color: "999999" })] }),
  ]}]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync('/mnt/user-data/outputs/Konceptoverblik_Seating_Stol.docx', buffer);
  console.log('Done');
});
