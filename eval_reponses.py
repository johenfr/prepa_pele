#!/usr/bin/env python
#  -*- coding: utf-8 -*-
"""
@File    :   eval_reponses.py
@Time    :   2024/03/09 09:26:01
@Version :   1.0
@Desc    :   
    Ce script traite les réponses à un formulaire Google Forms pour 
    le pèlerinage à Chartres.
    Le code génère deux fichiers Excel (resultats.xlsx et repas_nom.xlsx) 
    contenant les listes d'inscrits, les demandes de transport, les repas, 
    les services bénévoles (porteurs de croix, sécurité, logistique), 
    et les célébrations de messes.
    Étapes suivies:         
    1 : Lecture de la configuration des formulaires
    2 : Récupération des données (avec cache de 24h)
    3 : Analyse des questions (choix multiples, titres)
    4 : Transformation des choix multiples
    5 : Formatage des réponses en liste structurée
    6 : Initialisation des structures de données (inscrits, repas, services, messes)
    7 : Traitement des réponses individuelles selon le type de question
    8 : Traitement des repas pour les transports
    9 : Génération des fichiers Excel finaux
"""
import copy  # Pour créer des copies profondes de dictionnaires
import os  # Pour les opérations sur le système de fichiers
import datetime  # Pour la gestion des dates
import pprint  # Pour un affichage formaté des structures de données
import pickle  # Pour la sérialisation des données (cache local)
import subprocess  # Pour exécuter des commandes système
import json  # Pour lire les fichiers JSON de configuration
import shutil  # Pour les opérations de fichiers de haut niveau

# =============================================================================
# FONCTIONS UTILITAIRES
# =============================================================================

from googleapiclient.discovery import build
from google_auth_oauthlib.flow import InstalledAppFlow
from gforms import Form
from openpyxl import Workbook
from openpyxl import load_workbook
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter


def print_form(form_id):
    """
    Affiche les détails d'un formulaire Google Forms.
    
    Args:
        form_id: L'ID du formulaire Google Forms à afficher
    """
    url = f'https://docs.google.com/forms/d/{form_id}/edit'
    form = Form()

    form.load(url)
    print(form.to_str(indent=2))  # Représentation textuelle du formulaire


def retrieve_from_google_forms(form_id):
    """
    Récupère les questions et réponses d'un formulaire Google Forms.
    
    Gère l'authentification OAuth2 et met en cache les credentials.
    
    Args:
        form_id: L'ID du formulaire Google Forms
        
    Returns:
        Tuple (questions, réponses) contenant les données du formulaire
    """
    # Scopes nécessaires pour lire le formulaire et ses réponses
    SCOPES = "https://www.googleapis.com/auth/forms.body.readonly https://www.googleapis.com/auth/forms.responses.readonly"
    credentials = None
    
    # Vérification du cache d'credentials (fichier pickle)
    if os.path.exists('credentials.dat'):
        with open('credentials.dat', 'rb') as credentials_dat:
            credentials = pickle.load(credentials_dat)
        # Si les credentials ont expiré, on les supprime pour re-authentification
        if credentials.expired:
            os.remove('credentials.dat')
    
    # Si pas de cache valide, authentification OAuth2 via client_secret.json
    if not os.path.exists('credentials.dat'):
        flow = InstalledAppFlow.from_client_secrets_file(
            'client_secret.json', SCOPES)
        credentials = flow.run_local_server()
        # Sauvegarde des credentials pour réutilisation
        with open('credentials.dat', 'wb') as credentials_dat:
            pickle.dump(credentials, credentials_dat)
    
    # Construction du service Google Forms API
    service = build('forms', 'v1', credentials=credentials)

    # Récupération des questions du formulaire
    _questions = service.forms().get(formId=form_id).execute()
    # Récupération des réponses soumises
    _reponses = service.forms().responses().list(formId=form_id).execute()
    
    # Retourne les questions et les réponses (ou liste vide si pas de réponses)
    if 'responses' in _reponses.keys():
        return _questions['items'], _reponses['responses']
    return _questions['items'], []


def iter_dict(dico, item2find):
    """
    Parcourt récursivement un dictionnaire pour trouver une clé spécifique.
    Fonction utilitaire de débogage pour explorer les structures de données.
    
    Args:
        dico: Le dictionnaire ou conteneur à explorer
        item2find: Le nom de la clé à rechercher
    """
    if isinstance(dico, (tuple, list, set, frozenset)):
        # Parcourt les éléments d'une liste/tuple/set
        for _dico in dico:
            iter_dict(_dico, item2find)
    else:
        # Parcourt les clés du dictionnaire
        for clef, valeur in dico.items():
            if clef == item2find:
                # Trouvé ! On affiche la valeur
                print(valeur)
                pprint.pp(dico)
            elif isinstance(valeur, (tuple, list, set, frozenset, dict)):
                # Continue la recherche récursive
                iter_dict(valeur, item2find)
            elif 'title' in clef.lower():
                # Affiche aussi les titres trouvés
                print(valeur)


def vers_xlsx(dico, nom, xlsx, _freeze=None):
    """
    Convertit un dictionnaire en feuille Excel avec mise en forme.
    
    Gère différents types de données:
    - Dictionnaires imbriqués (clé -> dictionnaire)
    - Listes (clé -> liste de valeurs)
    - Valeurs simples (clé -> valeur)
    
    Args:
        dico: Le dictionnaire à convertir en Excel
        nom: Nom de la feuille à créer
        xlsx: Classeur Excel (Workbook)
        _freeze: Position des panes figées (ex: 'B2' pour figer ligne 1 et colonne A)
    """
    xlsx.create_sheet(nom)
    page = xlsx[nom]
    indice1 = 1
    indice2 = 1
    
    # Parcourt les données du dictionnaire
    for clef1, valeur1 in dico.items():
        if isinstance(valeur1, (dict)):
            # Cas 1: Sous-dictionnaire (clé -> dict de clés-valeurs)
            # En-tête en ligne 1
            cellule = page.cell(row=1, column=indice1) 
            cellule.value = clef1
            indice1 += len(valeur1.keys())
            # Sous-en-têtes en ligne 2, données en lignes suivantes
            for clef2, valeur2 in valeur1.items():
                cellule = page.cell(row=2, column=indice2) 
                cellule.value = clef2
                debut = 3
                for valeur3 in valeur2:
                    cellule = page.cell(row=debut, column=indice2) 
                    cellule.value = valeur3
                    debut += 1
                indice2 += 1
        elif isinstance(valeur1, (list)):
            # Cas 2: Liste (clé -> liste de valeurs)
            # En-tête en ligne 1, valeurs en colonnes suivantes
            cellule = page.cell(row=1, column=indice1) 
            cellule.value = clef1
            debut = 2
            for valeur2 in valeur1:
                cellule = page.cell(row=debut, column=indice1) 
                cellule.value = valeur2
                debut += 1
            indice1 += 1
        else:
            # Cas 3: Valeur simple (clé -> valeur unique)
            page.append([clef1, valeur1])
    
    # Configuration de la mise en page (ajustement à la page)
    page.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True, autoPageBreaks=False)
    
    # Ajustement automatique de la largeur des colonnes
    for col in page.columns:
        max_length = 0
        column = col[0].column_letter  # Lettre de la colonne (A, B, C, ...)
        for cell in col:
            if cell.value:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
        adjusted_width = (max_length + 1) * 1.005
        if adjusted_width > 80:
            adjusted_width = 80.0
        page.column_dimensions[column].width = adjusted_width
    
    # Optionnel: figer les panes
    if _freeze:
        page.freeze_panes = _freeze


def comparaison_xslx(fichier1, fichier2):
    """
    Compare deux fichiers Excel et surligne les différences en rouge.
    
    Args:
        fichier1: Fichier Excel à modifier (sera marqué avec les différences)
        fichier2: Fichier Excel de référence pour la comparaison
    """
    # Style de remplissage rouge pour les différences
    redFill = PatternFill(start_color='FFFF0000',
                   end_color='FFFF0000',
                   fill_type='solid')
    
    # Chargement des deux classeurs
    wk1 = load_workbook(fichier1)
    wk2 = load_workbook(fichier2)
    
    # Détermination du mode de comparaison (par lignes ou par colonnes)
    compare = 'ligne'
    for page in wk1.sheetnames:
        if wk1[page].freeze_panes is not None:
            if wk1[page].freeze_panes == 'B2':
                compare = 'ligne'
            else:
                compare = 'colone'
    
        # Comparaison par lignes
        if compare == 'ligne':
            lignes_a_comparer = list(wk2[page].iter_rows(values_only=True))
            for ligne in wk1[page].iter_rows():
                valeurs = tuple([cell.value for cell in ligne])
                if valeurs not in lignes_a_comparer:
                    # Surligne toute la ligne en rouge
                    for cellule in ligne:
                        cellule.fill = redFill
        
        # Comparaison par colonnes
        if compare == 'colone':
            max_col = max(wk1[page].max_column, wk2[page].max_column)
            for i in range(max_col):
                try:
                    # Si wk2 a plus de lignes que wk1, surligne la cellule d'en-tête
                    if len(wk2[page][get_column_letter(i)]) > len(wk1[page][get_column_letter(i)]):
                        wk1[page][get_column_letter(i)][1].fill = redFill
                    
                    col_a_comparer = [cell.value for cell in wk2[page][get_column_letter(i)]]
                    for cellule in wk1[page][get_column_letter(i)]:
                        if cellule.value not in col_a_comparer:
                            cellule.fill = redFill
                except ValueError:
                    if i == 0:
                        pass
    
    # Sauvegarde du fichier modifié
    wk1.save(fichier1)
    pass


# =============================================================================
# PROGRAMME PRINCIPAL
# =============================================================================

if __name__ == '__main__':
    # Mode débogage (affiche les détails du formulaire et des données)
    debug = False
    
    # Liste qui contiendra toutes les questions des formulaires
    questions = []
    # Liste qui contiendra toutes les réponses des formulaires
    reponses = []
    
    # =============================================================================
    # ÉTAPE 1: Lecture de la configuration des formulaires
    # =============================================================================
    # Le fichier JSON contient les IDs des formulaires Google Forms à traiter
    # Format: {"form_id": "nom_fichier_cache.dat"}
    with open("forms_id.json", "r") as fic:
        forms = json.load(fic)
    
    # =============================================================================
    # ÉTAPE 2: Récupération des données depuis Google Forms
    # =============================================================================
    # Pour chaque formulaire configuré:
    # - Vérifie si un cache local existe
    # - Si oui et récent (< 24h), utilise le cache
    # - Si non ou expiré, récupère les données depuis Google Forms
    if debug:
        for form_id, _dat in forms.items():
            print_form(form_id)
    
    for form_id, _dat in forms.items():
        # Vérification de la date d'export (cache de 24h)
        if os.path.exists(_dat):
            now = datetime.datetime.now()
            debut = now - datetime.timedelta(days=1)
            st = os.stat(_dat)
            date_f = datetime.datetime.fromtimestamp(st.st_mtime)
            # Supprime le cache s'il a plus de 24h
            if date_f < debut:
                os.remove(_dat)
        
        # Récupération des données (Google Forms ou cache)
        if not os.path.exists(_dat):
            _questions, _reponses = retrieve_from_google_forms(form_id)
            # Sauvegarde en cache local (pickle)
            with open(_dat, 'wb') as responses_dat:
                pickle.dump([_questions, _reponses], responses_dat)
        else:
            # Lecture du cache local
            with open(_dat, 'rb') as responses_dat:
                _questions, _reponses = pickle.load(responses_dat)
        
        # Accumulation des questions et réponses
        for item in _questions:
            questions.append(item)
        for item in _reponses:
            reponses.append(item)

    # =============================================================================
    # ÉTAPE 3: Mise en format du dictionnaire des questions
    # =============================================================================
    # Analyse des questions pour extraire:
    # - choice_dico: les questions à choix multiples avec leurs options
    # - question_dico: la correspondance ID de question -> titre
    
    if debug:
        pprint.pp(questions)
        with open("questions.json", "w") as fic:
            fic.write(pprint.pformat(questions))

    # Dictionnaires de travail
    question_dico = {}  # ID question -> titre
    choice_dico = {}    # ID question -> {choix, valeurs possibles}
    
    for item_dict in questions:
        # Traitement des questions simples (questionItem)
        if 'questionItem' in item_dict.keys():
            # Question à choix multiples
            if 'choiceQuestion' in item_dict['questionItem']['question'].keys():
                if item_dict['itemId'] not in choice_dico.keys():
                    choice_dico[item_dict['itemId']] = {'choix': item_dict['title'], 'valeurs': []}
                _list_valeurs = []
                for valeur in item_dict['questionItem']['question']['choiceQuestion']['options']:
                    try:
                        _list_valeurs.append(valeur['value'])
                    except KeyError:
                        # Les options peuvent avoir différents formats
                        for _clef in valeur.keys():
                            _list_valeurs.append(_clef)
                            break
                choice_dico[item_dict['itemId']]['valeurs'].append(_list_valeurs)
            
            # Enregistrement de la question
            if item_dict['questionItem']['question']['questionId'] not in question_dico.keys():
                question_dico[item_dict['questionItem']['question']['questionId']] = []
            question_dico[item_dict['questionItem']['question']['questionId']].append(item_dict['title'])
        
        # Traitement des groupes de questions (questionGroupItem - ex: grille)
        elif 'questionGroupItem' in item_dict.keys():
            if item_dict['itemId'] not in choice_dico.keys():
                choice_dico[item_dict['itemId']] = {'choix': item_dict['title'], 'valeurs': []}
            _list_valeurs = []
            for valeur in item_dict['questionGroupItem']['grid']['columns']['options']:
                _list_valeurs.append(valeur['value'])
            choice_dico[item_dict['itemId']]['valeurs'].append(_list_valeurs)
            
            # Chaque question de la grille
            for _quest in item_dict['questionGroupItem']['questions']:
                if _quest['questionId'] not in question_dico.keys():
                    question_dico[_quest['questionId']] = []
                question_dico[_quest['questionId']].append("%s %s" % (
                    item_dict['title'], ''.join(_quest['rowQuestion']['title'])))
    
    if debug:
        pprint.pp(question_dico)
    if debug:
        pprint.pp(reponses)
    
    # =============================================================================
    # ÉTAPE 4: Transformation des choix multiples
    # =============================================================================
    # Reforme les dictionnaires de choix pour un accès plus facile
    dico_choix = {}
    for clef in choice_dico.keys():
        # Vérification de cohérence des options (doit être un multiple de 2)
        if len(choice_dico[clef]['valeurs'][0]) * 2 != len(choice_dico[clef]['valeurs'][1]) + len(choice_dico[clef]['valeurs'][2]):
            # incohérence => on ignore
            continue
        dico_choix[choice_dico[clef]['choix']] = []
        for ind2 in range(len(choice_dico[clef]['valeurs'][0])):
            dico_choix[choice_dico[clef]['choix']].append([])
            for ind1 in range(len(choice_dico[clef]['valeurs'])):
                dico_choix[choice_dico[clef]['choix']][ind2].append(choice_dico[clef]['valeurs'][ind1][ind2])
    
    if debug:
        pprint.pp(dico_choix)
    # =============================================================================
    # ÉTAPE 5: Parsing des réponses en liste structurée
    # =============================================================================
    # Convertit les réponses Google Forms en liste de dictionnaires
    liste_reponses = []
    for item_dict in reponses:
        resp_dict = {'courriel': item_dict['respondentEmail']}
        for _clef, _item in item_dict['answers'].items():
            resp_dict[question_dico[_clef][0]] = []
            for valeur in _item['textAnswers']['answers']:
                resp_dict[question_dico[_clef][0]].append(valeur['value'])
        liste_reponses.append(copy.copy(resp_dict))
    
    # =============================================================================
    # ÉTAPE 6: Initialisation des structures de données pour le pèlerinage
    # =============================================================================
    # Ces dictionnaires contiendront toutes les informations organisées par catégorie
    
    if debug:
        for _id, valeur in question_dico.items():
            print("%s : %s" % (_id, valeur))

    # Liste principale des inscrits (informations personnelles)
    liste_inscrits = {
        'Nom': [],
        'Téléphone': [],
        'Prieuré': [],
        'Région': [],
        'Chapitre': [],
        'samedi matin': [],
        'samedi après-midi': [],
        'dimanche matin': [],
        'dimanche après-midi': [],
        'lundi matin': [],
        'langues': []
    }
    
    # Mapping des colonnes (adulte/enfant/adolescent)
    liste_colones = {
        'Je marche sur la colonne adulte ou enfant ? adultes': 'Adultes',
        'Je marche sur la colonne adulte ou enfant ? enfants': 'Enfants',
        'Je marche sur la colonne adulte ou enfant ? adolescents': 'Adolescents',
        'Je marche sur la colonne adulte ou enfant ? je ne marche pas': ''
    }
    
    # Personnes arrivant à des moments différents
    arrivee_differente = {}
    # Personnes partant avant la fin
    depart_different = {}
    # Demandes de transport entre colonnes
    transport = {}
    
    # =============================================================================
    # REPAS ADULTES - Comptage et liste nominative
    # =============================================================================
    # Comptage des repas (valeurs initiales avec correctifs pour erreurs connues)
    repas_adulte = {
        'samedi - petit-déjeuner': 0,
        'samedi - déjeuner (pique-nique)': -1,  # correctif mauvaise inscription
        'samedi - dîner (à table)': 0,
        'dimanche - petit-déjeuner': 0,
        'dimanche - déjeuner (pique-nique)': -1,  # correctif mauvaise inscription
        'dimanche - apéritif et dîner avec tous les confrères présents (à table)': 0,
        'lundi - petit-déjeuner': 0,
        'lundi - déjeuner (pique-nique)': 0,
        'lundi - dîner (pique-nique à emporter)': 0
    }
    # Liste nominative des adultes par repas
    repas_adulte_nominatif = {
        'samedi - petit-déjeuner': [],
        'samedi - déjeuner (pique-nique)': [],
        'samedi - dîner (à table)': [],
        'dimanche - petit-déjeuner': [],
        'dimanche - déjeuner (pique-nique)': [],
        'dimanche - apéritif et dîner avec tous les confrères présents (à table)': [],
        'lundi - petit-déjeuner': [],
        'lundi - déjeuner (pique-nique)': [],
        'lundi - dîner (pique-nique à emporter)': []
    }
    
    # =============================================================================
    # REPAS ENFANTS - Comptage et liste nominative
    # =============================================================================
    repas_enfant_nominatif = {
        'samedi - déjeuner (pique-nique)': [],
        'dimanche - déjeuner (pique-nique)': [],
    }
    repas_enfant = {
        'samedi - déjeuner (pique-nique)': -2,  # correctif mauvaise inscription
        'dimanche - déjeuner (pique-nique)': -1,  # correctif mauvaise inscription
    }
    
    # =============================================================================
    # SERVICES BÉNÉVOLES - Inscriptions aux différentes tâches
    # =============================================================================
    # Porteurs de croix (tête de colonne)
    porteurs_de_croix = {
        'samedi matin': [],
        'samedi après-midi': [],
        'dimanche matin': [],
        'dimanche après-midi': [],
        'lundi matin': []
    }
    # Régulation sécurité (marche avec le jalon)
    regulation_securite = {
        'samedi matin': [],
        'samedi après-midi': [],
        'dimanche matin': [],
        'dimanche après-midi': [],
        'lundi matin': []
    }
    # Logistique des bivouacs
    logistique_bivouacs = {
        'samedi matin': [],
        'samedi après-midi': [],
        'dimanche matin': [],
        'dimanche après-midi': [],
        'lundi matin': []
    }
    # Logistique des haltes
    logistique_haltes = {
        'samedi matin': [],
        'samedi après-midi': [],
        'dimanche matin': [],
        'dimanche après-midi': [],
        'lundi matin': []
    }
    # Éclopés (personnes blessées nécessitant un chariot)
    eclopes = {
        'samedi matin': [],
        'samedi après-midi': [],
        'dimanche matin': [],
        'dimanche après-midi': [],
        'lundi matin': []
    }
    # Aides aux chapitres sans aumônier
    aides_chapitres = {
        'samedi matin': [],
        'samedi après-midi': [],
        'dimanche matin': [],
        'dimanche après-midi': [],
        'lundi matin': []
    }
    
    # =============================================================================
    # MESSES - Inscriptions pour célébrer la messe
    # =============================================================================
    messes_greffiers = {
        'samedi': [],
        'dimanche': [],
        'lundi': []
    }
    messes_trou_moreau = {
        'samedi': [],
        'dimanche': [],
        'lundi': []
    }
    messes_st_nic = {
        'samedi': [],
        'dimanche': [],
        'lundi': []
    }
    messes_chartres = {
        'samedi': [],
        'dimanche': [],
        'lundi': []
    }
    messes_logistiques = {
        "samedi 18h30": [],
        "samedi 20h00": [],
        "dimanche 12h30": [],
        "dimanche 16h30": [],
        "dimanche 18h30": [],
        "dimanche 19h30": [],
    }
    
    # =============================================================================
    # DIVERS - Informations diverses
    # =============================================================================
    divers = {
        'lit en tente prêtres': 0,
        ' ': ' ',
        'Observations ou souhaits particuliers': ' ',
        '  ': ' ',
    }
    
    # =============================================================================
    # ÉTAPE 7: Traitement des réponses individuelles
    # =============================================================================
    # Parcourt chaque réponse et remplit les structures de données
    dico_nom_contacts = {}
    for item_dict in liste_reponses:
        # Ignore les personnes sans nom (inscription incomplète)
        if 'Nom' not in item_dict.keys() and 'Name' not in item_dict.keys():
            if debug:
                print('%s ne participera pas au pèlerinage' % item_dict['courriel'])
            continue
        
        # Construction du nom complet
        try:
            nom = '%s %s %s' % (item_dict['Titre'][0], item_dict['Nom'][0].upper(), item_dict['Prénom'][0])
        except KeyError:
            nom = '%s %s' % (item_dict['Titre'][0], item_dict['Nom'][0].upper())
        
        # Stockage du contact
        dico_nom_contacts[nom] = item_dict['courriel']
        liste_inscrits['Nom'].append(nom)
        
        # Informations prieuré/région/chapitre
        try:
            liste_inscrits['Prieuré'].append(item_dict['Prieuré, couvent ou paroisse (nom et localité)'][0])
        except KeyError:
            liste_inscrits['Prieuré'].append('')
        try:
            liste_inscrits['Région'].append(item_dict['Région :'][0])
        except KeyError:
            liste_inscrits['Région'].append('')
        try:
            liste_inscrits['Chapitre'].append(item_dict['Chapitre :'][0])
        except KeyError:
            liste_inscrits['Chapitre'].append('')
        try:
            liste_inscrits['Téléphone'].append(item_dict['Téléphone mobile'][0])
        except KeyError:
            liste_inscrits['Téléphone'].append('')
        try:
            liste_inscrits['langues'].append(', '.join(item_dict['Langues proposées pour les confessions']))
        except KeyError:
            liste_inscrits['langues'].append('')
        for demis in dico_choix['Je marche sur la colonne adulte ou enfant ?']:
            presence_demi = ''
            for colone in liste_colones.keys():
                if colone in item_dict.keys():
                    for demi in item_dict[colone]:
                        if demi in demis:
                            presence_demi = liste_colones[colone]
            liste_inscrits[demis[0]].append(presence_demi)
        
        if debug:
            print('- %s:' % nom)
        
        # =============================================================================
        # Traitement de chaque réponse selon le type de question
        # =============================================================================
        for _clef, _item in item_dict.items():
            # Ignorer les champs techniques
            if _clef in ['Nom et Prénom', 'Titre', 'Téléphone mobile', 'courriel']:
                continue
            
            if debug:
                print("    %s: %s" % (_clef, _item))
            
            # -----------------------------------------------------------------------------
            # Arrivée en cours de route
            # -----------------------------------------------------------------------------
            if  'Si j\'arrive en cours de route, je précise quand :' in _clef:
                _jour = _clef.split(' : ')[1]
                if item_dict[_clef][0] in dico_choix['Si j\'arrive en cours de route, je précise quand :'][0]:
                    continue
                if _jour not in arrivee_differente.keys():
                    arrivee_differente[_jour] = []
                precision = 'Si on doit venir vous chercher à la gare, précisez où et à quelle heure'
                if precision in item_dict.keys():
                    arrivee_differente[_jour].append("%s (%s) : %s" % (nom,
                                                                       item_dict['Téléphone mobile'][0],
                                                                       item_dict[precision][0]))
                else:
                    arrivee_differente[_jour].append("%s : à préciser (%s)" % (nom,
                                                                               item_dict['Téléphone mobile'][0]))
            # Transport entre les colones
            elif 'Je souhaite être véhiculé d\'une colonne à une autre' in _clef:
                sens = _clef.split(' autre ')[1]
                if sens not in transport.keys():
                    transport[sens] = {}
                for _jour in _item:
                    if _jour not in transport[sens].keys():
                        transport[sens][_jour] = []
                    try:
                        transport[sens][_jour].append("%s (%s)" % (nom, item_dict['Téléphone mobile'][0]))
                    except KeyError:
                        transport[sens][_jour].append("%s (pas de téléphone)" % nom)
            elif 'Je souhaite recevoir un plan de Chartres' in _clef:
                if 'autre' not in transport.keys():
                    transport['autre'] = {}
                if "n" not in _item[0].lower():
                    if 'plan de Chartres' not in transport['autre'].keys():
                        transport['autre']['plan de Chartres'] = []
                    try:
                        transport['autre']['plan de Chartres'].append("%s (%s - %s)" % 
                                                                      (nom,
                                                                       item_dict['Téléphone mobile'][0],
                                                                       item_dict['courriel'])
                                                                      )
                    except KeyError:
                        try:
                            transport['autre']['plan de Chartres'].append("%s (%s)" % (nom, item_dict['courriel']))
                        except KeyError:
                            transport['autre']['plan de Chartres'].append("%s (ni téléphone ni mail)" % nom)
            # Départ en cours de route
            elif 'Si je pars avant l\'arrivée à Paris, je précise quand :' in _clef:
                _jour = _clef.split(' : ')[1]
                if item_dict[_clef][0] in dico_choix['Si je pars avant l\'arrivée à Paris, je précise quand :'][0]:
                    continue
                if _jour not in transport.keys():
                    depart_different[_jour] = []
                precision = 'Si on doit vous conduire quelque part, précisez où et à quelle heure'
                if precision in item_dict.keys():
                    depart_different[_jour].append("%s (%s) : %s" % (nom,
                                                                     item_dict['Téléphone mobile'][0],
                                                                     item_dict[precision][0]))
                else:
                    depart_different[_jour].append("%s : à préciser (%s)" % (nom,
                                                                             item_dict['Téléphone mobile'][0]))
            # -----------------------------------------------------------------------------
            # Repas colonne adulte
            # -----------------------------------------------------------------------------
            elif 'Merci de me prévoir un repas au bivouac ou sur la colonne adultes' in _clef:
                _mes_choix=[]
                for _clef in dico_choix.keys():
                    if 'Merci de me prévoir un repas au bivouac ou sur la colonne adultes' in _clef:
                        _mes_choix = dico_choix[_clef]
                        break
                if len(_item) == 0:
                    _item.append('du petit déjeuner du samedi jusqu\'au déjeuner du lundi')
                    print("%s : pas de réponse pour la présence aux repas" % nom)
                for _jour in _item:
                    if 'du petit déjeuner du samedi jusqu\'au déjeuner du lundi' in _jour or \
                            'Saturday breakfast to Monday lunch' in _jour or \
                            'vom Frühstück am Samstag bis zum Mittagessen am Montag' in _jour:
                        for _repas in repas_adulte.keys():
                            repas_adulte[_repas] += 1
                        for _, _repas_nom in repas_adulte_nominatif.items():
                            _repas_nom.append(nom)
                            pass
                        break
                    elif _jour == "aucun":
                        break
                    else:
                        for list_j in _mes_choix:
                            if _jour in list_j:
                                repas_adulte[list_j[0]] += 1
                                repas_adulte_nominatif[list_j[0]].append(nom)
                                break
            # -----------------------------------------------------------------------------
            # Repas colonne enfant
            # -----------------------------------------------------------------------------
            elif 'Si je me trouve à midi sur la colonne enfants je m\'inscris pour être prévu au repas enfant' in _clef:
                _mes_choix=[]
                for _clef in dico_choix.keys():
                    if 'Si je me trouve à midi sur la colonne enfants je m\'inscris pour être prévu au repas enfant' in _clef:
                        _mes_choix = dico_choix[_clef]
                        break
                for _jour in _item:
                    for list_j in _mes_choix:
                        if _jour in list_j:
                            repas_enfant[list_j[0]] += 1
                            repas_enfant_nominatif[list_j[0]].append(nom)
                            break
            # Lit dans la tente prêtres (clergé)
            elif 'Je souhaite avoir un lit dans la tente prêtres (clergé)' in _clef:
                if _item[0] not in ['NON', 'NO', 'NEIN']:
                    divers['lit en tente prêtres'] += 1
            elif 'Chapitre des porteurs de croix (tête de colonne)' in _clef:
                for _jour in _item:
                    for demis in dico_choix["J'accepte d'aider les services suivants :"]:
                        if _jour in demis:
                            porteurs_de_croix[demis[0]].append(nom)
            # -----------------------------------------------------------------------------
            # Régulation sécurité
            # -----------------------------------------------------------------------------
            elif "Service 'Régulation sécurité' (marche avec le jalon)" in _clef:
                for _jour in _item:
                    for demis in dico_choix["J'accepte d'aider les services suivants :"]:
                        if _jour in demis:
                            regulation_securite[demis[0]].append(nom)
            # -----------------------------------------------------------------------------
            # Aide aux chapitres en manque d'aumônier
            # -----------------------------------------------------------------------------
            elif "Aide aux chapitres en manque d'aumônier" in _clef:
                for _jour in _item:
                    for demis in dico_choix["J'accepte d'aider les services suivants :"]:
                        if _jour in demis:
                            aides_chapitres[demis[0]].append(nom)
            # -----------------------------------------------------------------------------
            # Logistique des bivouacs
            # -----------------------------------------------------------------------------
            elif "Logistique des bivouacs (par demi-journée" in _clef:
                for _jour in _item:
                    for demis in dico_choix["J'accepte d'aider les services suivants :"]:
                        if _jour in demis:
                            logistique_bivouacs[demis[0]].append(nom)
            # -----------------------------------------------------------------------------
            # Logistique des haltes
            # -----------------------------------------------------------------------------
            elif "Logistique des haltes (service d'1/2h" in _clef:
                for _jour in _item:
                    for demis in dico_choix["J'accepte d'aider les services suivants :"]:
                        if _jour in demis:
                            logistique_haltes[demis[0]].append(nom)
            # -----------------------------------------------------------------------------
            # Éclopés (personnes blessées)
            # -----------------------------------------------------------------------------
            elif "Éclopés : méditations, chants et confessions" in _clef:
                for _jour in _item:
                    for demis in dico_choix["J'accepte d'aider les services suivants :"]:
                        if _jour in demis:
                            eclopes[demis[0]].append(nom)
            elif "Je célébrerai la sainte messe Bivouac Greffiers" in _clef:
                for _jour in _item:
                    for jours in dico_choix['Je célébrerai la sainte messe']:
                        if _jour in jours:
                            messes_greffiers[jours[0]].append(nom)
            elif "Je célébrerai la sainte messe Bivouac Trou Moreau" in _clef:
                for _jour in _item:
                    for jours in dico_choix['Je célébrerai la sainte messe']:
                        if _jour in jours:
                            messes_trou_moreau[jours[0]].append(nom)
            elif "Je célébrerai la sainte messe St Nicolas du Chardonnet" in _clef:
                for _jour in _item:
                    for jours in dico_choix['Je célébrerai la sainte messe']:
                        if _jour in jours:
                            messes_st_nic[jours[0]].append(nom)
            elif "Je célébrerai la sainte messe Chartres" in _clef:
                for _jour in _item:
                    for jours in dico_choix['Je célébrerai la sainte messe']:
                        if _jour in jours:
                            messes_chartres[jours[0]].append(nom)
            # -----------------------------------------------------------------------------
            # Messes - Services logistiques
            # -----------------------------------------------------------------------------
            elif "J'accepte de célébrer la messe pour les services de la logistique aux horaires suivants :" in _clef:
                for _jour in _item:
                    try:
                        messes_logistiques[_jour.split(' (')[0]].append(nom)
                    except KeyError:
                        if 'Option 7' in _jour.split(' (')[0]:
                            pass  # ligne supplémentaire dans le questionnaire allemand
                        else:
                            print('%s %s' % (nom, _item))
            
            # -----------------------------------------------------------------------------
            # Observations ou souhaits particuliers
            # -----------------------------------------------------------------------------
            elif "Observations ou souhaits particuliers" in _clef:
                for _jour in _item:
                    divers.update({nom: _item[0]})
            # else:
            #     print(_clef)
    # =============================================================================
    # ÉTAPE 8: Traitement des repas pour les transports
    # =============================================================================
    # Ajoute l'information des repas aux personnes utilisant le transport
    # TODO: ajouter les repas de midi pour les transports entre les colonnes + mail si E+A
    for _sens, transport_i in transport.items():
        for _jour, transport_j in transport_i.items():
            for indice, personne in enumerate(transport_j):
                _nom = personne.split(" (")[0]
                if 'samedi' in _jour:
                    nb_repas = 0
                    if _nom in repas_adulte_nominatif['samedi - déjeuner (pique-nique)']:
                        nb_repas+=1
                        transport_j[indice] += " repas A"
                    if _nom in repas_enfant_nominatif['samedi - déjeuner (pique-nique)']:
                        nb_repas+=1
                        transport_j[indice] += " repas E"
                    if nb_repas == 2:
                        transport_j[indice] += " (%s)" % dico_nom_contacts[_nom]
                elif 'dimanche' in _jour:
                    nb_repas = 0
                    if _nom in repas_adulte_nominatif['dimanche - déjeuner (pique-nique)']:
                        nb_repas+=1
                        transport_j[indice] += " repas A"
                    if _nom in repas_enfant_nominatif['dimanche - déjeuner (pique-nique)']:
                        nb_repas+=1
                        transport_j[indice] += " repas E"
                    if nb_repas == 2:
                        transport_j[indice] += " (%s)" % dico_nom_contacts[_nom]
    # =============================================================================
    # ÉTAPE 9: Génération des fichiers Excel
    # =============================================================================
    # Création des classeurs de résultats
    wb = Workbook()  # Classeur principal (résumé)
    wb2 = Workbook()  # Classeur secondaire (listes nominatives)
    # =============================================================================
    # ÉTAPE 4: Génération de chaque feuille Excel
    # =============================================================================
    # Crée une feuille pour chaque catégorie de données
    vers_xlsx(liste_inscrits, 'liste des inscrits', wb, 'B2')
    vers_xlsx(arrivee_differente, 'arrivée différente', wb, 'A2')
    vers_xlsx(depart_different, 'départ différent', wb, 'A2')
    vers_xlsx(transport, 'transport entre colones', wb, 'A3')
    vers_xlsx(repas_adulte, 'repas colone adulte', wb)
    vers_xlsx(repas_enfant, 'repas colone enfant', wb)
    vers_xlsx(divers, 'Divers', wb)
    vers_xlsx(porteurs_de_croix, 'porteurs de croix', wb, 'A2')
    vers_xlsx(regulation_securite, 'minist. régulation sécurité', wb, 'A2')
    vers_xlsx(aides_chapitres, 'minist. aux chapitres', wb, 'A2')
    vers_xlsx(logistique_bivouacs, 'minist. logistique des bivouacs', wb, 'A2')
    vers_xlsx(logistique_haltes, 'minist. logistique des haltes', wb, 'A2')
    vers_xlsx(eclopes, 'minist. éclopés', wb, 'A2')
    vers_xlsx(messes_logistiques, 'messes services logistiques', wb, 'A2')
    vers_xlsx(messes_chartres, 'messe à chartres', wb, 'A2')
    vers_xlsx(messes_st_nic, 'messe à st Nic', wb, 'A2')
    vers_xlsx(messes_trou_moreau, 'messe au Trou Moreau', wb, 'A2')
    vers_xlsx(messes_greffiers, 'messe aux Greffiers', wb, 'A2')
    vers_xlsx(repas_adulte_nominatif, 'repas adulte nominatif', wb2, 'A2')
    vers_xlsx(repas_enfant_nominatif, 'repas enfant nominatif', wb2, 'A2')

    #
    # =============================================================================
    # Sauvegarde et comparaison des résultats
    # =============================================================================
    # Suppression de la feuille par défaut
    del wb['Sheet']
    del wb2['Sheet']
    
    # Sauvegarde du fichier actuel
    if os.path.exists("vieux_resultats.xlsx"):
        os.remove("vieux_resultats.xlsx")
    shutil.copyfile("resultats.xlsx", "vieux_resultats.xlsx")  # Backup
    
    # Enregistrement des nouveaux fichiers
    wb.save("resultats.xlsx")
    wb2.save("repas_nom.xlsx")
    
    # Comparaison avec les anciens résultats (affiche les différences en rouge)
    comparaison_xslx("resultats.xlsx", "vieux_resultats.xlsx")
    
    # Ouverture automatique du fichier résultats
    subprocess.run(['open', "resultats.xlsx"], check=False)
