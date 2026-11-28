# Rapport Excel

Ce rapport aborde les points suivants:
1. Conformité des appareils électroniques
2. État de la batterie et des appareils
3. Utilisation des disques

## 1. Conformité des appareils électroniques

Deux conditions etaient necessaires pour qu'un appareil soit considere conforme:
1. Sa version du systeme d'exploitation devait etre conforme
2. Sa version de Chrome devait etre conforme# Rapport Excel

Ce rapport porte sur les points suivants:
1. Conformité des appareils électroniques
2. État des batteries et des appareils
3. Utilisation des disques


## 1. Conformité des appareils électroniques

Deux conditions étaient nécessairespour qu’un appareil soit considéré comme conforme :
1. Sa version du système d’exploitation devait être conforme aux exigences
2. Sa version de Chrome devait être conforme aux exigences

Les colonnes suivantes ont été utilisées pour déterminer si un appareil était conforme :

- **OS_Version** : Spécifie la version du système d’exploitation de l’appareil.
- **Chrome_Version** : Spécifie la version de Chrome de l’appareil.
- **OS_Compliance** : Utilise `XLOOKUP()` pour vérifier la version du système d’exploitation de l’appareil à l’aide d’un tableau de référence contenant les versions des systèmes d’exploitation et leur statut de conformité (`TRUE` ou `FALSE`).
- **Chrome_Compliance** : Utilise `IFERROR()`, `NUMBERVALUE()` et `TEXTBEFORE()` pour déterminer si la version de Chrome de l’appareil atteint la version minimale requise de `140.0.0.0`.
- **Compliance** : Renvoie `TRUE` si `OS_Compliance` et `Chrome_Compliance` sont toutes deux égales à `TRUE`; sinon, renvoie `FALSE`.
- **Reason** : Utilise des conditions `IF()` pour identifier si un appareil est non conforme en raison de sa version du système d’exploitation, de sa version de Chrome, ou des deux.

### 1.1. Conformité de la version de l’OS

Les versions d’OS ont été extraites dans un nouveau tableau à l’aide de la fonction `UNIQUE()` d’Excel. Une deuxième colonne a ensuite été ajoutée, dans laquelle chaque version d’OS a été manuellement associée à une valeur `TRUE` ou `FALSE` selon qu’elle était considérée comme conforme ou non.

### 1.2. Conformité de la version de Chrome

Toute version de Chrome antérieure à `140.0.0.0` était considérée comme non conforme. Les fonctions `IF()` et `TEXTSPLIT()` ont été utilisées pour évaluer chaque version de Chrome selon cette exigence, en renvoyant `TRUE` si la version était conforme et `FALSE` dans le cas contraire.

### 1.3. Resultats

![Conformite des appareils](./images/device_compliance.png)

