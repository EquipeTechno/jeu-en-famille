<#
.SYNOPSIS
    Télécharge des photos libres (Wikimedia Commons) pour un jeu de devinette.
.DESCRIPTION
    Demande combien de nouvelles photos télécharger, puis les place dans le dossier du script.
    Chaque photo a un ID unique (P0001.jpg, P0002.jpg, ...). Le fichier reponses.csv sert de
    corrigé et d'historique : un sujet déjà téléchargé n'est jamais repris.
.EXAMPLE
    .\Telecharger-PhotosDevinette.ps1
#>

$ErrorActionPreference = 'Stop'
$Destination = $PSScriptRoot
$Historique  = Join-Path $PSScriptRoot 'reponses.csv'

$Nombre = 0
do {
    $saisie = Read-Host 'Combien de nouvelles photos veux-tu télécharger? (0 à 500, 0 = seulement actualiser le jeu)'
} until ([int]::TryParse($saisie, [ref]$Nombre) -and $Nombre -ge 0 -and $Nombre -le 500)
$ProgressPreference    = 'SilentlyContinue'   # accélère beaucoup les téléchargements en PowerShell 5.1
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

# Wikimedia exige un User-Agent identifiable
$UserAgent = 'JeuDevinette/1.0 (usage educatif; script PowerShell)'

# Format : Catégorie | Réponse affichée | Titre de l'article Wikipédia anglais
$Liste = @'
Animal|Lion|Lion
Animal|Tigre|Tiger
Animal|Éléphant|African bush elephant
Animal|Girafe|Giraffe
Animal|Zèbre|Plains zebra
Animal|Panda géant|Giant panda
Animal|Koala|Koala
Animal|Kangourou|Red kangaroo
Animal|Ours polaire|Polar bear
Animal|Renard roux|Red fox
Animal|Loup|Wolf
Animal|Raton laveur|Raccoon
Animal|Porc-épic|North American porcupine
Animal|Castor|North American beaver
Animal|Orignal|Moose
Animal|Paresseux|Sloth
Animal|Caméléon|Chameleon
Animal|Tortue verte|Green sea turtle
Animal|Alligator|American alligator
Animal|Rainette aux yeux rouges|Agalychnis callidryas
Animal|Axolotl|Axolotl
Animal|Poisson-clown|Ocellaris clownfish
Animal|Pieuvre|Octopus
Animal|Hippocampe|Seahorse
Animal|Méduse|Jellyfish
Animal|Étoile de mer|Starfish
Oiseau|Manchot empereur|Emperor penguin
Oiseau|Flamant rose|American flamingo
Oiseau|Harfang des neiges|Snowy owl
Oiseau|Pygargue à tête blanche|Bald eagle
Oiseau|Paon|Indian peafowl
Oiseau|Toucan|Toco toucan
Oiseau|Colibri|Ruby-throated hummingbird
Oiseau|Macareux moine|Atlantic puffin
Insecte et petite bête|Abeille|Western honey bee
Insecte et petite bête|Papillon monarque|Monarch butterfly
Insecte et petite bête|Coccinelle|Coccinella septempunctata
Insecte et petite bête|Libellule|Dragonfly
Insecte et petite bête|Mante religieuse|Mantis religiosa
Insecte et petite bête|Sauterelle|Grasshopper
Insecte et petite bête|Fourmi|Ant
Insecte et petite bête|Escargot|Cornu aspersum
Insecte et petite bête|Scorpion|Scorpion
Insecte et petite bête|Tarentule|Tarantula
Végétal et champignon|Ananas|Pineapple
Végétal et champignon|Kiwi (fruit)|Kiwifruit
Végétal et champignon|Brocoli|Broccoli
Végétal et champignon|Citrouille|Pumpkin
Végétal et champignon|Fraise|Strawberry
Végétal et champignon|Tournesol|Common sunflower
Végétal et champignon|Cactus saguaro|Saguaro
Végétal et champignon|Amanite tue-mouches|Amanita muscaria
Objet|Violon|Violin
Objet|Accordéon|Accordion
Objet|Vélo|Bicycle
Objet|Machine à écrire|Typewriter
Objet|Boussole|Compass
Objet|Sablier|Hourglass
Objet|Cadenas|Padlock
Objet|Ciseaux|Scissors
Objet|Parapluie|Umbrella
Objet|Télescope|Telescope
Objet|Microscope|Microscope
Objet|Phare|Lighthouse
Objet|Montgolfière|Hot air balloon
Objet|Bouilloire|Kettle
Objet|Taille-crayon|Pencil sharpener
Objet|Agrafeuse|Stapler
Objet|Ampoule électrique|Incandescent light bulb
Objet|Ancre|Anchor
Objet|Brosse à dents|Toothbrush
Objet|Appareil photo|Camera
Objet|Guitare|Guitar
Objet|Globe terrestre|Globe
Objet|Loupe|Magnifying glass
Animal|Guépard|Cheetah
Animal|Léopard|Leopard
Animal|Jaguar|Jaguar
Animal|Puma|Cougar
Animal|Lynx|Lynx
Animal|Hyène|Spotted hyena
Animal|Gorille|Gorilla
Animal|Chimpanzé|Chimpanzee
Animal|Orang-outan|Orangutan
Animal|Lémur catta|Ring-tailed lemur
Animal|Rhinocéros|White rhinoceros
Animal|Hippopotame|Hippopotamus
Animal|Chameau de Bactriane|Bactrian camel
Animal|Dromadaire|Dromedary
Animal|Lama|Llama
Animal|Bison|American bison
Animal|Cerf de Virginie|White-tailed deer
Animal|Caribou|Reindeer
Animal|Sanglier|Wild boar
Animal|Écureuil gris|Eastern gray squirrel
Animal|Tamia|Eastern chipmunk
Animal|Moufette|Striped skunk
Animal|Loutre|Eurasian otter
Animal|Blaireau|European badger
Animal|Hérisson|European hedgehog
Animal|Chauve-souris|Bat
Animal|Tatou|Armadillo
Animal|Fourmilier géant|Giant anteater
Animal|Ornithorynque|Platypus
Animal|Wombat|Common wombat
Animal|Suricate|Meerkat
Animal|Phacochère|Common warthog
Animal|Okapi|Okapi
Animal|Gnou|Blue wildebeest
Animal|Chèvre|Goat
Animal|Mouton|Sheep
Animal|Vache|Cattle
Animal|Cheval|Horse
Animal|Âne|Donkey
Animal|Cochon|Pig
Animal|Lapin|European rabbit
Animal|Cochon d'Inde|Guinea pig
Animal|Chat|Cat
Animal|Chien|Dog
Animal|Morse|Walrus
Animal|Phoque|Harbor seal
Animal|Otarie|California sea lion
Animal|Dauphin|Common bottlenose dolphin
Animal|Orque|Orca
Animal|Baleine à bosse|Humpback whale
Animal|Béluga|Beluga whale
Animal|Lamantin|West Indian manatee
Animal|Grand requin blanc|Great white shark
Animal|Requin-marteau|Hammerhead shark
Animal|Raie manta|Manta ray
Animal|Poisson-lune|Ocean sunfish
Animal|Poisson-globe|Pufferfish
Animal|Poisson rouge|Goldfish
Animal|Homard|American lobster
Animal|Crabe|Crab
Animal|Crevette|Shrimp
Animal|Calmar|Squid
Animal|Oursin|Sea urchin
Animal|Corail|Coral
Animal|Iguane vert|Green iguana
Animal|Gecko|Gecko
Animal|Dragon de Komodo|Komodo dragon
Animal|Cobra|Indian cobra
Animal|Python|Ball python
Animal|Crapaud|Common toad
Animal|Salamandre tachetée|Fire salamander
Oiseau|Autruche|Common ostrich
Oiseau|Émeu|Emu
Oiseau|Kiwi (oiseau)|Kiwi (bird)
Oiseau|Pélican|American white pelican
Oiseau|Cygne|Mute swan
Oiseau|Canard colvert|Mallard
Oiseau|Bernache du Canada|Canada goose
Oiseau|Héron|Great blue heron
Oiseau|Cigogne blanche|White stork
Oiseau|Grue du Japon|Red-crowned crane
Oiseau|Grand-duc|Eurasian eagle-owl
Oiseau|Effraie des clochers|Barn owl
Oiseau|Faucon pèlerin|Peregrine falcon
Oiseau|Vautour|Griffon vulture
Oiseau|Ara|Scarlet macaw
Oiseau|Cacatoès|Sulphur-crested cockatoo
Oiseau|Perruche|Budgerigar
Oiseau|Cardinal rouge|Northern cardinal
Oiseau|Geai bleu|Blue jay
Oiseau|Mésange|Black-capped chickadee
Oiseau|Merle d'Amérique|American robin
Oiseau|Grand corbeau|Common raven
Oiseau|Pigeon|Rock dove
Oiseau|Grand pic|Pileated woodpecker
Oiseau|Martin-pêcheur|Common kingfisher
Oiseau|Dindon sauvage|Wild turkey
Oiseau|Coq|Chicken
Oiseau|Goéland|European herring gull
Oiseau|Huard|Common loon
Insecte et petite bête|Bourdon|Bumblebee
Insecte et petite bête|Guêpe|Wasp
Insecte et petite bête|Mouche|Housefly
Insecte et petite bête|Moustique|Mosquito
Insecte et petite bête|Cigale|Cicada
Insecte et petite bête|Grillon|Cricket (insect)
Insecte et petite bête|Lucane cerf-volant|Lucanus cervus
Insecte et petite bête|Luciole|Firefly
Insecte et petite bête|Termite|Termite
Insecte et petite bête|Phasme|Phasmatodea
Insecte et petite bête|Chenille|Caterpillar
Insecte et petite bête|Paon-du-jour|Aglais io
Insecte et petite bête|Perce-oreille|Earwig
Insecte et petite bête|Mille-pattes|Millipede
Insecte et petite bête|Ver de terre|Earthworm
Insecte et petite bête|Limace|Slug
Végétal et champignon|Pomme|Apple
Végétal et champignon|Banane|Banana
Végétal et champignon|Orange|Orange (fruit)
Végétal et champignon|Citron|Lemon
Végétal et champignon|Poire|Pear
Végétal et champignon|Pêche|Peach
Végétal et champignon|Cerise|Cherry
Végétal et champignon|Raisin|Grape
Végétal et champignon|Melon d'eau|Watermelon
Végétal et champignon|Mangue|Mango
Végétal et champignon|Papaye|Papaya
Végétal et champignon|Grenade (fruit)|Pomegranate
Végétal et champignon|Figue|Common fig
Végétal et champignon|Avocat|Avocado
Végétal et champignon|Noix de coco|Coconut
Végétal et champignon|Fruit du dragon|Pitaya
Végétal et champignon|Carambole|Carambola
Végétal et champignon|Litchi|Lychee
Végétal et champignon|Bleuet|Blueberry
Végétal et champignon|Framboise|Raspberry
Végétal et champignon|Tomate|Tomato
Végétal et champignon|Carotte|Carrot
Végétal et champignon|Pomme de terre|Potato
Végétal et champignon|Oignon|Onion
Végétal et champignon|Ail|Garlic
Végétal et champignon|Poivron|Bell pepper
Végétal et champignon|Aubergine|Eggplant
Végétal et champignon|Concombre|Cucumber
Végétal et champignon|Chou-fleur|Cauliflower
Végétal et champignon|Artichaut|Artichoke
Végétal et champignon|Asperge|Asparagus
Végétal et champignon|Maïs|Maize
Végétal et champignon|Radis|Radish
Végétal et champignon|Betterave|Beetroot
Végétal et champignon|Gingembre|Ginger
Végétal et champignon|Arachide|Peanut
Végétal et champignon|Rose|Rose
Végétal et champignon|Tulipe|Tulip
Végétal et champignon|Orchidée|Orchidaceae
Végétal et champignon|Lavande|Lavandula
Végétal et champignon|Pissenlit|Taraxacum
Végétal et champignon|Nénuphar|Nymphaeaceae
Végétal et champignon|Bambou|Bamboo
Végétal et champignon|Fougère|Fern
Végétal et champignon|Baobab|Adansonia digitata
Végétal et champignon|Dionée attrape-mouche|Venus flytrap
Végétal et champignon|Aloès|Aloe vera
Végétal et champignon|Morille|Morchella
Végétal et champignon|Chanterelle|Chanterelle
Objet|Piano|Piano
Objet|Batterie (musique)|Drum kit
Objet|Trompette|Trumpet
Objet|Saxophone|Saxophone
Objet|Flûte traversière|Western concert flute
Objet|Harpe|Harp
Objet|Banjo|Banjo
Objet|Harmonica|Harmonica
Objet|Xylophone|Xylophone
Objet|Cornemuse|Bagpipes
Objet|Métronome|Metronome
Objet|Marteau|Hammer
Objet|Tournevis|Screwdriver
Objet|Scie|Saw
Objet|Hache|Axe
Objet|Pelle|Shovel
Objet|Pince|Pliers
Objet|Perceuse|Drill
Objet|Échelle|Ladder
Objet|Brouette|Wheelbarrow
Objet|Arrosoir|Watering can
Objet|Fourchette|Fork
Objet|Cuillère|Spoon
Objet|Fouet de cuisine|Whisk
Objet|Râpe|Grater
Objet|Grille-pain|Toaster
Objet|Mélangeur|Blender
Objet|Théière|Teapot
Objet|Passoire|Colander
Objet|Rouleau à pâtisserie|Rolling pin
Objet|Tire-bouchon|Corkscrew
Objet|Ouvre-boîte|Can opener
Objet|Réveille-matin|Alarm clock
Objet|Montre|Watch
Objet|Chandelle|Candle
Objet|Lampe à l'huile|Kerosene lamp
Objet|Lampe de poche|Flashlight
Objet|Chaise berçante|Rocking chair
Objet|Balai|Broom
Objet|Aspirateur|Vacuum cleaner
Objet|Fer à repasser|Clothes iron
Objet|Machine à coudre|Sewing machine
Objet|Épingle à linge|Clothespin
Objet|Dé à coudre|Thimble
Objet|Fermeture éclair|Zipper
Objet|Lunettes|Glasses
Objet|Peigne|Comb
Objet|Stylo-plume|Fountain pen
Objet|Calculatrice|Calculator
Objet|Trombone à papier|Paper clip
Objet|Boulier|Abacus
Objet|Jumelles|Binoculars
Objet|Stéthoscope|Stethoscope
Objet|Thermomètre|Thermometer
Objet|Aimant|Magnet
Objet|Tourne-disque|Phonograph
Objet|Dés|Dice
Objet|Dominos|Dominoes
Objet|Yo-yo|Yo-yo
Objet|Cerf-volant|Kite
Objet|Planche à roulettes|Skateboard
Objet|Patin à glace|Ice skate
Objet|Raquette à neige|Snowshoe
Objet|Traîneau|Sled
Objet|Canot|Canoe
Objet|Voilier|Sailboat
Objet|Tracteur|Tractor
Objet|Locomotive à vapeur|Steam locomotive
Objet|Hélicoptère|Helicopter
Objet|Sous-marin|Submarine
Objet|Moulin à vent|Windmill
Objet|Feu de circulation|Traffic light
Objet|Borne-fontaine|Fire hydrant
Objet|Extincteur|Fire extinguisher
'@ -split "`r?`n" | Where-Object { $_ } | ForEach-Object {
    $c = $_ -split '\|'
    [pscustomobject]@{ Categorie = $c[0]; Reponse = $c[1]; Article = $c[2] }
}

# Objets supplémentaires lus dans objets.txt (à côté du script), sans doublons avec la liste ci-dessus
$fichierObjets = Join-Path $PSScriptRoot 'objets.txt'
if (Test-Path -LiteralPath $fichierObjets) {
    $nomsConnus = @{}
    $articlesConnus = @{}
    foreach ($s in $Liste) { $nomsConnus[$s.Reponse] = $true; $articlesConnus[$s.Article] = $true }

    $Liste = @($Liste) + @(
        foreach ($ligne in (Get-Content -LiteralPath $fichierObjets -Encoding UTF8)) {
            if ($ligne.StartsWith('#') -or $ligne -notmatch '\|') { continue }
            $reponse, $article = $ligne.Split('|') | ForEach-Object { $_.Trim() }
            if ($nomsConnus.ContainsKey($reponse) -or $articlesConnus.ContainsKey($article)) { continue }
            $nomsConnus[$reponse] = $true
            $articlesConnus[$article] = $true
            [pscustomobject]@{ Categorie = 'Objet'; Reponse = $reponse; Article = $article }
        }
    )
} else {
    Write-Warning "objets.txt est introuvable à côté du script : seule la liste de base est utilisée."
}

function Invoke-AvecReprise {
    param([scriptblock]$Action)
    $maxEssais = 5
    for ($essai = 1; $essai -le $maxEssais; $essai++) {
        try { return & $Action }
        catch {
            if ($essai -eq $maxEssais) { throw }

            $reponseHttp = $_.Exception.Response
            $attente = 3 * $essai
            if ($reponseHttp -and [int]$reponseHttp.StatusCode -eq 429) {
                # Trop de requêtes : on respecte le délai demandé par le serveur, s'il y en a un
                $delai = 0
                try { $delai = [int]$reponseHttp.Headers.RetryAfter.Delta.TotalSeconds } catch { }   # PowerShell 7
                if (-not $delai) { try { $delai = [int]$reponseHttp.Headers['Retry-After'] } catch { } }   # PowerShell 5.1
                $attente = [Math]::Max($delai, 20 * $essai)
                Write-Host "Le serveur demande de ralentir, pause de $attente secondes..." -ForegroundColor Yellow
            }
            Start-Sleep -Seconds $attente
        }
    }
}

function Get-InfoPhoto {
    param([string]$Article)

    # 1) Photo principale (sous licence libre) de l'article Wikipédia
    $url = 'https://en.wikipedia.org/w/api.php?action=query&format=json&formatversion=2&redirects=1' +
           '&prop=pageimages&piprop=name&pilicense=free&titles=' + [uri]::EscapeDataString($Article)
    $r = Invoke-AvecReprise { Invoke-RestMethod -Uri $url -UserAgent $UserAgent -TimeoutSec 30 }
    $fichier = @($r.query.pages)[0].pageimage
    if (-not $fichier) { return $null }

    # 2) Détails du fichier : adresse de la version 1920 px, dimensions, auteur, licence
    $url = 'https://commons.wikimedia.org/w/api.php?action=query&format=json&formatversion=2' +
           '&prop=imageinfo&iiprop=url%7Csize%7Cmime%7Cextmetadata&iiurlwidth=1920&titles=' +
           [uri]::EscapeDataString("File:$fichier")
    $r = Invoke-AvecReprise { Invoke-RestMethod -Uri $url -UserAgent $UserAgent -TimeoutSec 30 }
    return @(@($r.query.pages)[0].imageinfo)[0]
}

$resultats = New-Object System.Collections.Generic.List[object]

# --- reponses.csv : corrigé ET historique, un ID par photo ---
$histo    = New-Object System.Collections.Generic.List[object]
$dejaPris = @{}
$script:dernierId = 0

function Add-Historique {
    param($Photo)
    # Conserve l'ID existant, sinon attribue le suivant
    if ($Photo.Id) {
        $numero = [int]$Photo.Id.Substring(1)
    } else {
        $numero = $script:dernierId + 1
    }
    $script:dernierId = [Math]::Max($script:dernierId, $numero)

    $histo.Add([pscustomobject]@{
        Id        = 'P{0:D4}' -f $numero
        Fichier   = $Photo.Fichier
        Reponse   = $Photo.Reponse
        Categorie = $Photo.Categorie
        Auteur    = $Photo.Auteur
        Licence   = $Photo.Licence
        Source    = $Photo.Source
    })
    $dejaPris[$Photo.Reponse] = $true
    # Réécrit à chaque photo : rien n'est perdu si le script est interrompu
    $histo | Export-Csv -Path $Historique -NoTypeInformation -Encoding UTF8 -UseCulture
}

if (Test-Path $Historique) {
    $sources = @($Historique)
} else {
    # Première exécution : reprend les photos téléchargées avec les anciennes versions
    $images  = [Environment]::GetFolderPath('MyPictures')
    $sources = @(Get-ChildItem -Path (Join-Path $images 'JeuDevinette\historique.csv'),
                                     (Join-Path $images 'JeuDevinette_*\reponses.csv') -ErrorAction SilentlyContinue |
                 ForEach-Object { $_.FullName })
}

# Lecture complète avant réécriture
$anciennes = @(foreach ($csv in $sources) { Import-Csv -Path $csv -UseCulture -Encoding UTF8 })
foreach ($l in ($anciennes | Sort-Object { -not $_.Id })) {
    if (-not $dejaPris.ContainsKey($l.Reponse)) { Add-Historique $l }
}

# Les nouveaux téléchargements sont seulement des objets (les photos déjà présentes restent)
$disponibles = @($Liste | Where-Object { $_.Categorie -eq 'Objet' -and -not $dejaPris.ContainsKey($_.Reponse) })
Write-Host "$($dejaPris.Count) sujets déjà utilisés, $($disponibles.Count) encore disponibles." -ForegroundColor Cyan
if ($disponibles.Count -eq 0) { Write-Warning 'Tous les sujets ont été utilisés.' }

# Ordre aléatoire : chaque exécution donne un jeu différent
foreach ($item in ($disponibles | Sort-Object { Get-Random })) {
    if ($resultats.Count -ge $Nombre) { break }

    try {
        $info = Get-InfoPhoto -Article $item.Article

        # On garde seulement les photos JPEG assez grandes pour une projection 1080p
        if (-not $info -or $info.mime -ne 'image/jpeg' -or ($info.width -lt 1600 -and $info.height -lt 1080)) {
            Write-Warning "$($item.Reponse) : aucune photo assez bonne, on passe."
            continue
        }

        $nomFichier = 'P{0:D4}.jpg' -f ($script:dernierId + 1)
        $source = if ($info.thumburl) { $info.thumburl } else { $info.url }
        $cible  = Join-Path $Destination $nomFichier
        Invoke-AvecReprise { Invoke-WebRequest -Uri $source -OutFile $cible -UserAgent $UserAgent -UseBasicParsing -TimeoutSec 60 }

        $auteur = ([string]$info.extmetadata.Artist.value -replace '<[^>]+>', ' ' -replace '\s+', ' ').Trim()
        Add-Historique ([pscustomobject]@{
            Fichier   = $nomFichier
            Reponse   = $item.Reponse
            Categorie = $item.Categorie
            Auteur    = [Net.WebUtility]::HtmlDecode($auteur)
            Licence   = [string]$info.extmetadata.LicenseShortName.value
            Source    = [string]$info.descriptionurl
        })
        $resultats.Add($nomFichier)
        Write-Host ("[{0}/{1}] {2}" -f $resultats.Count, $Nombre, $nomFichier) -ForegroundColor Green
        Start-Sleep -Seconds 2   # on ménage les serveurs
    }
    catch {
        Write-Warning "$($item.Reponse) : $($_.Exception.Message)"
    }
}

if ($Nombre -gt 0 -and $resultats.Count -eq 0) {
    Write-Warning "Aucune photo téléchargée. Vérifie la connexion Internet ou le proxy."
}

# photos.js : liste lue par Jeu.html (toutes les images du dossier, même ajoutées à la main)
$corrige = @{}
foreach ($h in $histo) { if ($h.Fichier) { $corrige[$h.Fichier] = $h.Reponse } }

$pourLeJeu = @(Get-ChildItem -LiteralPath $PSScriptRoot -File |
    Where-Object { $_.Extension -match '^\.(jpe?g|png|webp|gif|bmp)$' } |
    ForEach-Object {
        $reponse = if ($corrige.ContainsKey($_.Name)) { $corrige[$_.Name] } else { $_.BaseName }
        [pscustomobject]@{ fichier = $_.Name; reponse = $reponse }
    })
$json = ConvertTo-Json -InputObject $pourLeJeu -Compress
Set-Content -LiteralPath (Join-Path $PSScriptRoot 'photos.js') -Value "window.PHOTOS = $json;" -Encoding UTF8
Write-Host "$($pourLeJeu.Count) photos prêtes pour Jeu.html" -ForegroundColor Cyan

Write-Host "`n$($resultats.Count) nouvelles photos dans : $Destination" -ForegroundColor Cyan
Write-Host "Corrigé : $Historique" -ForegroundColor Cyan
if ($resultats.Count -lt $Nombre) { Write-Warning "Moins de photos que demandé. Relance le script au besoin." }
Invoke-Item $Destination
