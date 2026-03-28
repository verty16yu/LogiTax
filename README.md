🛠️ LogiTax v3.2 - Pilotage Industriel & Fiscal
LogiTax est une solution open-source de gestion et de simulation fiscale conçue spécifiquement pour les entreprises de logistique industrielle (comme RTIndustrie Service).

L'outil permet de calculer instantanément la rentabilité nette d'une opération en comparant les deux régimes fiscaux algériens : le Régime Réel (TVA, TAP, IBS) et le Régime IFU (Imposition Forfaitaire Unique).

🚀 Fonctionnalités Clés
Simulateur Fiscal Double : Comparez le bénéfice net entre le mode Réel et IFU avant de valider une offre commerciale.

Calculs Automatisés : Gestion automatique de la TVA collectée/déductible, de la TAP (1%) et de l'IBS (26%).

Analyse de Marge : Affichage de la marge brute et de la marge nette en pourcentage pour chaque ligne.

Export Excel : Génération de rapports .xlsx en un clic pour votre comptable.

Dashboard Visuel : Graphiques dynamiques (Matplotlib) pour visualiser la répartition Achats / Taxes / Profit.

Identité Industrielle : Interface moderne avec thème sombre optimisée pour le secteur technique.

📦 Installation
Cloner le dépôt :

Bash
git clone https://github.com/verty16yu/LogiTax.git
cd LogiTax
Installer les dépendances :

Bash
pip install customtkinter matplotlib openpyxl Pillow
Lancer l'application :

Bash
python rti_app.py
🏗️ Architecture Technique
Interface : CustomTkinter (UI Moderne & Responsive).

Data : Exportation via openpyxl.

Visualisation : Intégration de Matplotlib dans Tkinter.

Compilation : Compatible PyInstaller pour distribution en .exe.

🛡️ Licence & Signature
Ce logiciel est fourni en open-source.
Propriété de base : © 2026 RTIndustrie Service.
Développeur : verty.