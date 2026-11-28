# Rapport Excel

Ce rapport aborde les points suivants:
1. [Conformité des appareils électroniques](https://github.com/bhagyasree-9/Excel/blob/main/report-fr.md#1-conformit%C3%A9-des-appareils-%C3%A9lectroniques)
2. État de la batterie et des appareils
3. Utilisation des disques

## 1. Conformité des appareils électroniques

Deux conditions étaient nécessaires pour qu’un appareil soit considéré comme conforme :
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

### 1.3. Résultats

![Conformité des appareils](./images/fr/conformite-appareils.png)

À l’aide d’un tableau croisé dynamique, les appareils ont été répartis en trois catégories : *Conforme*, *Non conforme* ou *Pas un appareil*. Le graphique obtenu montre que 234 appareils ne sont pas conformes, 140 le sont, et que 126 éléments ne sont pas des appareils.

Pour comprendre pourquoi ces 234 appareils ne sont pas conformes, un autre tableau croisé dynamique a été créé. Cette fois, il permet de compter le nombre d’occurrences de chaque valeur dans la colonne *Reason* du tableau de données.

![Raisons de non-conformité](./images/fr/raisons-non-conformite.png)

Parmi les 234 appareils non conformes, 15 ont une version de Chrome non conforme, 105 ont une version d'OS non conforme, et les autres ont des versions non conformes à la fois de Chrome et de l'OS.




