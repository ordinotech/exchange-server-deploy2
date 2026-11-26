[← Labo 1 (déploiement initial du serveur Exchange)](https://github.com/ordinotech/exchange-server-deploy)

# Labo 2 : certificats, DNS et connecteurs sous Exchange 2019

Suite directe du labo 1 ci-dessus : même serveur Exchange, même domaine `entreprisegl.local`, mais cette fois on sort du minimum viable pour passer en configuration réaliste. L'auto-signé du premier labo laisse place à un vrai certificat émis par une autorité de certification interne, les enregistrements DNS nécessaires à Autodiscover sont posés, Outlook Anywhere est configuré pour l'interne comme pour l'externe, et les connecteurs de messagerie sont vérifiés et complétés. À la fin, un courriel part réellement du serveur vers l'extérieur (jusqu'à se heurter aux politiques anti-spam de Gmail et du Cégep, ce qui en dit long sur le fonctionnement réel de la chaîne SMTP).

**Stack** : Windows Server · Active Directory Certificate Services (ADCS) · Exchange Server 2019 · DNS · PowerShell · Outlook

## Sommaire

1. Certificat (CSR, CA, import et activation)
2. Enregistrements DNS (3 records + SRV Autodiscover)
3. URLs internes / externes (Autodiscover, Outlook Anywhere)
4. Connecteurs (Receive et Send)
5. Domaine accepté et politique d'adresses courriel
6. Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications

---

# 1- Certificat (CSR, CA, import et activation)

## Générer la CSR

### **Ajouter les rôles et fonctionnalités de ADCS**

Sur DC01

![Générer la CSR](images/01-generer-la-csr.png)

![Générer la CSR](images/02-generer-la-csr-2.png)

![Générer la CSR](images/03-generer-la-csr-3.png)

<aside>
🗣

Sans **Certification Authority Web Enrollment**, la seule façon de soumettre une requête à la CA ou de récupérer un certificat émis, c'est via la console MMC ou PowerShell, directement sur le DC. Ici on doit soumettre la CSR générée sur EXCHANGE01, une autre machine. Ce rôle ajoute l'interface web `/certsrv`, accessible depuis n'importe quel poste du domaine, et c'est exactement ce qu'on utilise un peu plus loin pour coller le contenu du `.csr` et récupérer le `.cer` signé.

</aside>

### Configurer la CA

![Générer la CSR](images/04-generer-la-csr-4.png)

![Générer la CSR](images/05-generer-la-csr-5.png)

![Générer la CSR](images/06-generer-la-csr-6.png)

<aside>
🗣

Une CA **Enterprise** est intégrée à Active Directory : elle publie automatiquement son certificat racine dans AD, et tous les postes du domaine (DC, EXCHANGE01, WinClient) héritent de cette confiance via la stratégie de groupe, sans qu'on ait à importer manuellement le certificat racine sur chaque machine. Une CA **Standalone** n'a pas ce lien avec AD : il faudrait distribuer et installer le certificat racine à la main partout, et gérer les modèles de certificats manuellement plutôt que par les gabarits AD. Vu qu'on est dans un domaine entreprisegl.local avec des machines jointes, Enterprise est le choix logique.

</aside>

![Générer la CSR](images/07-generer-la-csr-7.png)

*Clé privée* → **Créer une nouvelle clé privée**

![Générer la CSR](images/08-generer-la-csr-8.png)

*Validité* → 5 ans

![Générer la CSR](images/09-generer-la-csr-9.png)

Verification de la configuration 

![Générer la CSR](images/10-generer-la-csr-10.png)

<u>CSR Generating - Sur Exchange01 maintenant</u>

On crée un dossier - cert 

![Générer la CSR](images/11-generer-la-csr-11.png)

```powershell
New-ExchangeCertificate -GenerateRequest -SubjectName "cn=mail.entreprisegl.local" `
 -DomainName mail.entreprisegl.local,autodiscover.entreprisegl.local,exchange01.entreprisegl.local `
 -PrivateKeyExportable $true -Path C:\cert\entreprisegl.csr
```

<aside>
🗣

![Générer la CSR](images/12-generer-la-csr-12.png)

Cette commande est au style **Exchange 2013/2010**. Dans **Exchange 2019** , le paramètre `-Path` a été retiré de `New-ExchangeCertificate -GenerateRequest`

</aside>

```powershell
$CertRequest = New-ExchangeCertificate -GenerateRequest -SubjectName "cn=mail.entreprisegl.local" `
 -DomainName mail.entreprisegl.local,autodiscover.entreprisegl.local,exchange01.entreprisegl.local `
 -PrivateKeyExportable $true

Set-Content -Path C:\cert\entreprisegl.csr -Value $CertRequest
```

- `$CertRequest = New-ExchangeCertificate -GenerateRequest ...` : on capture dans une variable le texte base64 de la CSR que la cmdlet renvoie, au lieu de perdre ce résultat à l’écran.
- `Set-Content -Path C:\cert\entreprisegl.csr -Value $CertRequest` : on écrit nous-mêmes ce contenu dans le fichier `.csr`, puisque la cmdlet ne le fait plus pour nous.

![Générer la CSR](images/13-generer-la-csr-13.png)

## Soumettre la CSR à la CA

### **Autoriser les noms alternatifs (SAN) sur la CA sur le DC**

Par défaut, une CA d’entreprise Microsoft **refuse** les noms alternatifs (SAN) contenus dans une CSR externe, pour des raisons de sécurité. Si tu sautes cette étape, le certificat émis n’aura que `mail.entreprisegl.local` et pas `autodiscover.entreprisegl.local` ni `exchange01.entreprisegl.local`  et OWA affichera une erreur de certificat. 

Sur le DC,  `regedit`. Allez dans :`HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\CertSvc\Configuration\entreprisegl-CA\PolicyModules\CertificateAuthority_MicrosoftDefault.Policy`

1. La valeur **EditFlags** (DWORD).

![Soumettre la CSR à la CA](images/14-soumettre-la-csr-a-la-ca.png)

Il faut y ajouter le flag `EDITF_ATTRIBUTESUBJECTALTNAME2` (`0x00040000`) 
0x0011014e + 0x00040000 = 0x0015014e

![Soumettre la CSR à la CA](images/15-soumettre-la-csr-a-la-ca-2.png)

Dans `services.msc` → redémarre le service **Services de certificats Active Directory (CertSvc)**

### Soumettre la requête

Copier le contenue du fichier `C:\cert\entreprisegl.csr` sur EXCHANGE01 avec le Bloc-notes

![Soumettre la CSR à la CA](images/16-soumettre-la-csr-a-la-ca-3.png)

![Soumettre la CSR à la CA](images/17-soumettre-la-csr-a-la-ca-4.png)

Request a certificate → Advanced certificate request → Submit a certificate request by using a base-64-encoded CMC…
Colle le contenu du `.csr` dans le champ Saved Request

<aside>
🗣

L'autre option, **Request a certificate** (User certificate, Web Server, etc.), sert à *générer une nouvelle demande* directement depuis le formulaire web : la CA crée la paire de clés et la CSR pour nous. Ici on a déjà notre propre CSR, générée sur EXCHANGE01 avec `New-ExchangeCertificate -GenerateRequest`, qui contient déjà le bon sujet (`mail.entreprisegl.local`) et les bons SAN. On veut donc **soumettre notre fichier existant**, pas en refaire une : c'est exactement ce que fait l'option **Submit a certificate request by using a base-64-encoded CMC or PKCS #10 file**, qui accepte un contenu de CSR déjà prêt, collé tel quel.

</aside>

![Soumettre la CSR à la CA](images/18-soumettre-la-csr-a-la-ca-5.png)

Choisis **Encodage Base 64**, puis **Télécharger le certificat** (fichier `.cer`)

![Soumettre la CSR à la CA](images/19-soumettre-la-csr-a-la-ca-6.png)

## Importer et activer le certificat

Sur EXCHANGE01 , on navigue vers `https://exchange01.entreprisegl.local/ecp`

![Importer et activer le certificat](images/20-importer-et-activer-le-certificat.png)

Servers → Certificates

![Importer et activer le certificat](images/21-importer-et-activer-le-certificat-2.png)

Functionality to Export, Import & Renew certificates and Creation & Completion of certificate request has been removed from Exchange admin center. Instead, use cmdlets

**Import du certificat (ligne de commande) :**

Dans l’Exchange Management Shell sur EXCHANGE01 :

```powershell
Import-ExchangeCertificate -FileData ([Byte[]]$(Get-Content -Path "C:\cert\entreprisegl.cer" -Encoding Byte -ReadCount 0))
```

- `Import-ExchangeCertificate` : la cmdlet qui remplace la fonction retirée de l’EAC. Elle associe le certificat émis par la CA à la clé privée déjà en attente sur Exchange
- `FileData` : attend le contenu du fichier sous forme de tableau d’octets, pas un chemin de fichier texte
- `Get-Content -Path "C:\cert\entreprisegl.cer" -Encoding Byte -ReadCount 0` : lit le fichier `.cer` en binaire brut (`Encoding Byte`) et en une seule fois (`ReadCount 0`, au lieu de le découper en plusieurs lots), puis `[Byte[]]` convertit ce résultat en tableau d’octets attendu par `FileData`

![Importer et activer le certificat](images/22-importer-et-activer-le-certificat-3.png)

Vérification

![Importer et activer le certificat](images/23-importer-et-activer-le-certificat-4.png)

## Activer pour les services (IIS, SMTP)

Choisir le certificat et le crayon puis services 

![Activer pour les services (IIS, SMTP)](images/24-activer-pour-les-services-iis-smtp.png)

<u>Ou en ligne de commande</u> 

```powershell
$thumb = (Get-ExchangeCertificate | Where-Object {$_.Subject -eq "CN=mail.entreprisegl.local" -and $_.Status -eq "Valid"}).ThumbprintEnable-ExchangeCertificate -Thumbprint $thumb -Services IIS,SMTP
```

- `Where-Object {$_.Subject -eq "CN=mail.entreprisegl.local" -and $_.Status -eq "Valid"}` : filtre précis pour cibler uniquement notre certificat validé par la CA, en évitant toute confusion avec l’auto-signé du labo 1 (`CN=EXCHANGE01`)
- `Services IIS,SMTP` : assigne ce certificat à IIS et à SMTP

## Tester OWA sans erreur de certificat

[https://exchange01.entreprisegl.local/owa](https://exchange01.entreprisegl.local/owa) sur le WinClient
Il n’y a pas **d’avertissement de certificat** puisque `exchange01.entreprisegl.local` fait partie des noms alternatifs (SAN) de notre certificat signé par la CA.

![Tester OWA sans erreur de certificat](images/25-tester-owa-sans-erreur-de-certificat.png)

![Tester OWA sans erreur de certificat](images/26-tester-owa-sans-erreur-de-certificat-2.png)

Le certificat est bien :

- Émis pour `mail.entreprisegl.local` (notre CN),
- Émis par `entreprisegl-DC01-CA` (notre CA interne, pas auto-signé),
- Valide du 10/11/2026 au 9/11/2028 (les 2 ans du modèle Web Server).

# 2- Enregistrements DNS (3 records + SRV Autodiscover)

Dans le DNS Manager sur le DC

**Les 3 enregistrements nécessaires pour Exchange :**

1. **A** : `mail.entreprisegl.local` → IP d’EXCHANGE01 (c’est le nom que les clients et le certificat utilisent)
2. **A** : `autodiscover.entreprisegl.local` → IP d’EXCHANGE01 (requis pour la découverte automatique Outlook)
3. **MX** : pour le domaine, pointant vers `mail.entreprisegl.local` (nécessaire pour que les systèmes de messagerie  internes ou externes  sachent où livrer le courrier pour `entreprisegl.local`)

### Enregistrement A pour mail

![2- Enregistrements DNS (3 records + SRV Autodiscover)](images/27-2-enregistrements-dns-3-records-srv-autodiscover.png)

### Enregistrement A pour autodiscover

![2- Enregistrements DNS (3 records + SRV Autodiscover)](images/28-2-enregistrements-dns-3-records-srv-autodiscover-2.png)

### Enregistrement MX

![2- Enregistrements DNS (3 records + SRV Autodiscover)](images/29-2-enregistrements-dns-3-records-srv-autodiscover-3.png)

### Enregistrement SRV

Right CLick sur entreprisegl.local → Other new record

![2- Enregistrements DNS (3 records + SRV Autodiscover)](images/30-2-enregistrements-dns-3-records-srv-autodiscover-4.png)

![2- Enregistrements DNS (3 records + SRV Autodiscover)](images/31-2-enregistrements-dns-3-records-srv-autodiscover-5.png)

<aside>
🗣

L'enregistrement A `autodiscover.entreprisegl.local` fait l'affaire pour un client qui sait déjà former cette URL (le cas le plus courant, utilisé par la majorité des clients Outlook modernes). Le SRV `_autodiscover._tcp` est une méthode de repli : certains clients plus anciens, ou dans des scénarios où le nom de domaine du client ne correspond pas directement au domaine du serveur mail, interrogent plutôt ce record pour découvrir le nom d'hôte et le port du service Autodiscover, sans avoir besoin de deviner le préfixe `autodiscover.`. Les deux coexistent par robustesse: le A pour le cas standard, le SRV comme filet de sécurité pour le reste.

</aside>

Verification depuis autre machine 

![2- Enregistrements DNS (3 records + SRV Autodiscover)](images/32-2-enregistrements-dns-3-records-srv-autodiscover-6.png)

# 3- URLs internes / externes (Autodiscover, Outlook Anywhere)

**A. Configurer l’URL interne d’Autodiscover** 

Dans l’Exchange Management Shell sur EXCHANGE01 

```powershell
Set-ClientAccessService -Identity EXCHANGE01 -AutodiscoverServiceInternalUri https://mail.entreprisegl.local/Autodiscover/Autodiscover.xml
```

- `AutodiscoverServiceInternalUri` : l’URL que les clients **internes au domaine** (joints à AD) utilisent pour découvrir automatiquement leurs paramètres de messagerie. On pointe vers `mail.entreprisegl.local`

**B. Configurer Outlook Anywhere**

```powershell
Get-OutlookAnywhere | Set-OutlookAnywhere -ExternalHostname mail.entreprisegl.local -InternalHostname exchange01.entreprisegl.local
```

- `Get-OutlookAnywhere | Set-OutlookAnywhere` : récupère la configuration existante du proxy RPC/HTTP et la modifie.
- `ExternalHostname mail.entreprisegl.local` : nom utilisé par les clients hors réseau interne (simulé ici, puisqu’on n’a pas de vrai domaine public).
- `InternalHostname exchange01.entreprisegl.local` : nom utilisé par les clients internes au domaine

<aside>
⛔

![3- URLs internes / externes (Autodiscover, Outlook Anywhere)](images/33-3-urls-internes-externes-autodiscover-outlook-anyw.png)

Il manque `-ExternalClientsRequireSsl $true` : indique que les clients externes doivent obligatoirement chiffrer leur connexion RPC/HTTP en TLS. On vient d’installer un vrai certificat signé par notre CA, donc on exige le chiffrement plutôt que de l’autoriser en clair.

![3- URLs internes / externes (Autodiscover, Outlook Anywhere)](images/34-3-urls-internes-externes-autodiscover-outlook-anyw-2.png)

`-ExternalClientAuthenticationMethod Negotiate` : précise comment les clients externes s’authentifient auprès du proxy RPC/HTTP. `Negotiate` (Kerberos/NTLM) est la méthode standard et la plus compatible pour un client Outlook joint à un domaine comme le nôtre contrairement à `Basic`, qui transmettrait les identifiants en clair (sécurisé seulement si combiné à SSL, mais `Negotiate` reste le choix recommandé par défaut).

![3- URLs internes / externes (Autodiscover, Outlook Anywhere)](images/35-3-urls-internes-externes-autodiscover-outlook-anyw-3.png)

`-InternalClientsRequireSsl $true` : même logique que pour les clients externes, mais pour les clients internes. Puisque EXCHANGE01 a maintenant un vrai certificat valide (plus besoin de tolérer du trafic non chiffré), on exige SSL des deux côtés, interne comme externe.

</aside>

```powershell
Get-OutlookAnywhere | Set-OutlookAnywhere -ExternalHostname mail.entreprisegl.local -InternalHostname exchange01.entreprisegl.local -ExternalClientsRequireSsl $true -ExternalClientAuthenticationMethod Negotiate -InternalClientsRequireSsl $true
```

![3- URLs internes / externes (Autodiscover, Outlook Anywhere)](images/36-3-urls-internes-externes-autodiscover-outlook-anyw-4.png)

Vérification

```powershell
Get-OutlookAnywhere | Format-List ExternalHostname, InternalHostname, ExternalClientsRequireSsl, InternalClientsRequireSsl, ExternalClientAuthenticationMethod
```

![3- URLs internes / externes (Autodiscover, Outlook Anywhere)](images/37-3-urls-internes-externes-autodiscover-outlook-anyw-5.png)

Test depuis le client 

![3- URLs internes / externes (Autodiscover, Outlook Anywhere)](images/38-3-urls-internes-externes-autodiscover-outlook-anyw-6.png)

![3- URLs internes / externes (Autodiscover, Outlook Anywhere)](images/39-3-urls-internes-externes-autodiscover-outlook-anyw-7.png)

<aside>
🗣

Le test de connectivité Outlook propose normalement plusieurs méthodes de découverte combinées (Guessmart, authentification sécurisée Guessmart, Autodiscover). En ne gardant que **Use Autodiscover**, on élimine les méthodes de repli qui pourraient masquer un problème: si le test réussit, ça prouve que c'est bien notre configuration Autodiscover (DNS + URL interne + certificat) qui fonctionne, et pas une heuristique de secours qui aurait deviné les bons paramètres autrement.

</aside>

Résultat 

![3- URLs internes / externes (Autodiscover, Outlook Anywhere)](images/40-3-urls-internes-externes-autodiscover-outlook-anyw-8.png)

![3- URLs internes / externes (Autodiscover, Outlook Anywhere)](images/41-3-urls-internes-externes-autodiscover-outlook-anyw-9.png)

![3- URLs internes / externes (Autodiscover, Outlook Anywhere)](images/42-3-urls-internes-externes-autodiscover-outlook-anyw-10.png)

# 4- Connecteurs (Receive et Send)

```powershell
Get-ReceiveConnector | Format-Table Name, Bindings, TransportRole, Enabled -AutoSize
Get-SendConnector | Format-Table Name, AddressSpaces, Enabled -AutoSize
```

- `Get-ReceiveConnector` : liste tous les connecteurs de réception configurés sur Exchange : ce sont les « portes d’entrée » qui définissent sur quelle adresse IP/port le serveur accepte du courrier entrant, et selon quelles règles.
- `Format-Table Name, Bindings, TransportRole, Enabled` : n’affiche que les colonnes utiles pour notre décision dont le nom, l’IP/port d’écoute (`Bindings`), le rôle de transport (`HubTransport` = backend interne, `FrontendTransport` = frontal, premier point de contact) et s’il est actif.

![4- Connecteurs (Receive et Send)](images/43-4-connecteurs-receive-et-send.png)

`Default Frontend EXCHANGE01` occupe déjà `0.0.0.0:25`. Si on exécutait la commande  `New-ReceiveConnector -Bindings 0.0.0.0:25`, Exchange refuserait car deux connecteurs ne peuvent pas écouter sur la même combinaison IP:port. Donc, **l**e nouveau Receive Connector n’est pas nécessaire, le `Default Frontend` remplit déjà ce rôle.

**Send Connectors :** la commande ne renvoie rien : aucun connecteur d’envoi n’existe. Celui-ci, par contre, est nécessaire, puisque sans lui, Exchange ne peut acheminer aucun courrier vers l’extérieur 

### Création du Send Connector

```powershell
New-SendConnector -Name "Internet Send" -AddressSpaces * -SourceTransportServers EXCHANGE01 -DnsRoutingEnabled $true -UseExternalDNSServersEnabled $true
```

- `Name "Internet Send"` : nom du connecteur.
- `AddressSpaces *` : le connecteur gère **tous** les domaines de destination externes. Ce champ sert justement à filtrer quels domaines passent par quel connecteur.
- `SourceTransportServers EXCHANGE01` :  précise quel serveur Exchange peut utiliser ce connecteur pour envoyer du courrier
- `DnsRoutingEnabled $true` : active le routage par résolution DNS (MX) plutôt que par un relais SMTP fixe, nécessaire pour trouver automatiquement les serveurs de réception de n’importe quel domaine externe
- `UseExternalDNSServersEnabled $true` : force l’utilisation des serveurs DNS **externes** configurés sur le service de transport, plutôt que le DNS interne du domaine. Logique, puisque notre DNS interne (`DC01`) ne connaît pas les enregistrements MX publics de `gmail.com`.

![4- Connecteurs (Receive et Send)](images/44-4-connecteurs-receive-et-send-2.png)

<aside>
🗣

La sortie confirme la création du connecteur : `Internet Send` apparaît avec `AddressSpaces` à `SMTP:*;1`, ce qui veut dire qu'il accepte n'importe quel domaine de destination avec une priorité de 1, et `Enabled` à `True`. C'est la preuve que la commande a réussi et que le connecteur est actif, prêt à acheminer du courrier sortant dès qu'un message est déposé pour un domaine externe.

</aside>

# 5- Domaine accepté et politique d'adresses courriel

On vérifie d’abord

![5- Domaine accepté et politique d'adresses courriel](images/45-5-domaine-accepte-et-politique-d-adresses-courriel.png)

- `entreprisegl.local` existe déjà comme domaine accepté, type `Authoritative`, marqué `Default : True`. Pas besoin de `New-AcceptedDomain` , le recréer échouerait (« nom déjà utilisé »).
- `Default Policy` existe déjà, avec le gabarit `SMTP:@entreprisegl.local`. Pas besoin de `New-EmailAddressPolicy` ; il faut modifier celle-ci avec `Set-EmailAddressPolicy`, pas en créer une deuxième du même nom.

### <u>Commandes</u>

**Domaine accepté** : rien à faire, déjà en place et correct.

**Politique d’adresses courriel** :

```powershell
Set-EmailAddressPolicy -Identity "Default Policy" -EnabledEmailAddressTemplates "SMTP:%g.%s@entreprisegl.local"
Update-EmailAddressPolicy -Identity "Default Policy"
```

- `Set-EmailAddressPolicy` : remplace `New-EmailAddressPolicy` de l’énoncé : on modifie la politique existante plutôt que d’en créer une en double.
- `EnabledEmailAddressTemplates "SMTP:%g.%s@entreprisegl.local"` : définit le gabarit d’adresse SMTP principale. `%g` = prénom (*given name*), `%s` = nom de famille (*surname*) : équivalent du `firstname.lastname` de l’énoncé
- `Update-EmailAddressPolicy -Identity "Default Policy"` : applique rétroactivement la politique à toutes les boîtes aux lettres existantes, pour qu’elles reçoivent une adresse conforme au nouveau gabarit.

Véréfication

```powershell
Get-EmailAddressPolicy -Identity "Default Policy" | Format-List EnabledEmailAddressTemplates
```

![5- Domaine accepté et politique d'adresses courriel](images/46-5-domaine-accepte-et-politique-d-adresses-courriel-2.png)

# 6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications

```powershell
Get-Mailbox | Update-Recipient
```

`Update-Recipient` force Exchange à réappliquer/rafraîchir les attributs Exchange (adresses proxy, appartenance aux politiques, etc.) sur les objets destinataires. En temps normal, cette commande sert surtout quand une boîte aux lettres ou un compte a été créé/modifié **directement dans Active Directory** (hors Exchange), pour que les attributs Exchange se resynchronisent. Ici, comme nos boîtes existantes (etudiant1, etudiant2, professeur) ont toutes été créées proprement via les cmdlets Exchange, cette commande est plutôt un rafraîchissement de routine , pas strictement nécessaire mais sans danger. C’est logique de la lancer maintenant puisqu’on vient de changer la politique d’adresses (elle forcera chaque boîte existante à vérifier qu’elle respecte le nouveau gabarit).

### Créer la boîte d’Alice (commande corrigée)

```powershell
New-Mailbox -Name "Alice Smith" -Alias alice -UserPrincipalName alice@entreprisegl.local ` -Password (ConvertTo-SecureString "P@ssw0rd123!" -AsPlainText -Force) ` -FirstName Alice -LastName Smith -Database "DB_ETUDIANTS"
```

**Explication des corrections :**

- `UserPrincipalName alice@entreprisegl.local` : domaine adapté au nôtre.
- `Database "DB_ETUDIANTS"` : corrigé pour pointer vers la vraie base existante, où se trouvent déjà les autres boîtes du labo.

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/47-6-nouvelle-boite-outlook-autodiscover-courriel-ext.png)

Test

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/48-6-nouvelle-boite-outlook-autodiscover-courriel-ext-2.png)

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/49-6-nouvelle-boite-outlook-autodiscover-courriel-ext-3.png)

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/50-6-nouvelle-boite-outlook-autodiscover-courriel-ext-4.png)

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/51-6-nouvelle-boite-outlook-autodiscover-courriel-ext-5.png)

Allow

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/52-6-nouvelle-boite-outlook-autodiscover-courriel-ext-6.png)

Je n’ai pas rentré les informations selon le nouveau gabarit qui a été configuré donc j’ai eu cette erreur premierement

Puis jai repris avec Alice.Smith@entreprisegl.local au lieu de alice@entreprisegl.local

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/53-6-nouvelle-boite-outlook-autodiscover-courriel-ext-7.png)

Test mail externe

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/54-6-nouvelle-boite-outlook-autodiscover-courriel-ext-8.png)

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/55-6-nouvelle-boite-outlook-autodiscover-courriel-ext-9.png)

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/56-6-nouvelle-boite-outlook-autodiscover-courriel-ext-10.png)

Le courriel a bien **quitté le réseau interne, traversé Internet, et atteint le vrai serveur mail de Google** .La chaîne complète (Send Connector → DNS public → connexion SMTP externe chiffrée) fonctionne. Le seul blocage est une politique anti-spam de Gmail, hors de portée d’un domaine `.local` non enregistré publiquement

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/57-6-nouvelle-boite-outlook-autodiscover-courriel-ext-11.png)

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/58-6-nouvelle-boite-outlook-autodiscover-courriel-ext-12.png)

Le serveur de messagerie  du cégep a bloqué le message avant même de regarder le contenu : l’adresse IP publique sortante de mon réseau  est déjà présente sur la liste noire Spamhaus.

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/59-6-nouvelle-boite-outlook-autodiscover-courriel-ext-13.png)

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/60-6-nouvelle-boite-outlook-autodiscover-courriel-ext-14.png)

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/61-6-nouvelle-boite-outlook-autodiscover-courriel-ext-15.png)

Ici, la chaîne complète Exchange → Send Connector → DNS public → connexion SMTP → remise dans la boîte distante a fonctionné de bout en bout, sans aucun blocage intermédiaire

---

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/62-6-nouvelle-boite-outlook-autodiscover-courriel-ext-16.png)

![6- Nouvelle boîte, Outlook (Autodiscover), courriel externe et vérifications](images/63-6-nouvelle-boite-outlook-autodiscover-courriel-ext-17.png)

- **Receive Connectors** : les 5 connecteurs, intacts, dont `Default Frontend EXCHANGE01` avec les bons groupes de permissions.
- **Send Connector** : `Internet Send`, correctement configuré, source = EXCHANGE01.
- **Certificats** : notre certificat `Microsoft Exchange`  actif sur **IIS, SMTP**, et le `Microsoft Exchange Server Auth Certificate` intact sur SMTP