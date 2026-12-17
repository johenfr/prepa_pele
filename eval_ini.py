#!/usr/bin/env python
# noqa: EXE001
#  -*- coding: utf-8 -*-
"""
@File    :   eval_ini.py
@Time    :   2024/03/09 09:26:01
@Version :   1.0
@Desc    :
    Ce script décrit les structures de données pour le pèlerinage
"""

# =============================================================================
# Initialisation des structures de données pour le pèlerinage
# =============================================================================
# Ces dictionnaires contiendront toutes les informations organisées par catégorie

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
    'samedi - déjeuner (pique-nique)': 0,
    'samedi - dîner (à table)': 0,
    'dimanche - petit-déjeuner': 0,
    'dimanche - déjeuner (pique-nique)': 0,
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
    'samedi - déjeuner (pique-nique)': 0,  # correctif mauvaise inscription
    'dimanche - déjeuner (pique-nique)': 0,  # correctif mauvaise inscription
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