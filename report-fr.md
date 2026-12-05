# Rapport Excel

Ce rapport aborde les points suivants:
1. [Conformité des appareils électroniques](https://github.com/bhagyasree-9/Excel/blob/main/report-fr.md#1-conformit%C3%A9-des-appareils-%C3%A9lectroniques)
2. [État de la batterie et des appareils](https://github.com/bhagyasree-9/Excel/blob/main/report-fr.md#2-%C3%A9tat-des-batteries-et-des-appareils)
3. [Utilisation de l'espace disque]()

## 1. Conformité des appareils électroniques

Pour la conformité des appareils électroniques, les éléments suivants étaient considérés comme des *appareils* :
- Ordinateurs portables
- Tablettes
- Téléphones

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

## 2. État des batteries et des appareils

Pour évaluer l'état des appareils, les éléments suivants étaient considérés comme des *appareils* :
- Ordinateurs portables
- Tablettes
- Téléphones
- Écouteurs

L'état des batteries et des appareils était évalué selon les deux critères suivants :
1. La batterie devait être au-dessus d'un seuil de santé prédéfini pour être considérée comme en bon état.
2. L'appareil devait avoir plus de 365 jours restants avant sa date de fin définie pour être considéré comme étant en bon état du point de vue de son cycle de vie.

Les colonnes suivantes étaient utilisées pour déterminer l'état d'un appareil :

- **Battery_mAH** : La capacité actuelle estimée de la batterie.
- **Design_Battery_mAH** : La capacité d'origine estimée de la batterie.
- **Battery_Health** : L'état de la batterie en pourcentage, calculé avec la formule \( \frac{\text{Battery\_mAh}}{\text{Design\_Battery\_mAh}} \).
- **Battery_Status** : Le statut de la batterie en fonction de la valeur calculée dans *Battery_Health*.
- **End_Date** : La date de fin définie de l'appareil.
- **Days_Until_End** : Utilise la fonction `DAYS()` pour calculer le nombre de jours restants pour un appareil.
- **Lifecycle_Status** : Le statut du cycle de vie de l'appareil en fonction du nombre de jours restants dans *Days_Until_End*.

### 2.1. État de la batterie

*Battery_mAH* et *Design_Battery_mAH* étaient des valeurs données. Le pourcentage de capacité de la batterie était calculé dans la colonne *Battery_Health* à l'aide de la formule suivante : $ \frac{\text{Battery\_mAh}}{\text{Design\_Battery\_mAh}} $.

Ensuite, le statut de la batterie était défini dans la colonne *Battery_Status* en utilisant les critères indiqués dans le tableau ci-dessous :

| Etat de batterie | Statut de batterie |
| :---: | :---: |
| 90-100 % | **Excellent** |
| 80-89 % | **Bon** |
| 70-79 % | **Dégradé** |
| En dessous de 70 % | **Critique** |

### 2.2. Statut du cycle de vie des appareils

La colonne *End_Date* contenait des valeurs de date données. Le nombre de jours restants était calculé à l'aide de la fonction `DAYS()` et inscrit dans la colonne *Days_Until_End*. Ensuite, le statut du cycle de vie de l'appareil était défini selon le tableau suivant :

| Jours restants | Status de cycle de vie |
| :---: | :---: |
| Plus de 365 jours | **Actif** |
| Entre 1 et 365 jours | **Fin de vie imminente** |
| Moins de 0 jour et indiqué comme actif | **Fin de vie** |
| Moins de 0 jour et indiqué comme inactif | **Retiré du service** |

### 2.3. Résultats

![Statut de la batterie](./images/fr/etat-batterie.png)

À l'aide d'un nouveau tableau croisé dynamique, les appareils étaient classés selon l'état de leur batterie : *Excellent*, *Bon*, *Dégradé* ou *Critique*. Le graphique généré à partir de ce tableau montre les résultats suivants : les batteries de 54 appareils sont en excellent état, tandis que 129 ont une bonne capacité de batterie. En revanche, 93 appareils ont des batteries dégradées et les batteries de 121 appareils sont dans un état critique.

Ensuite, afin de vérifier le cycle de vie des appareils, un autre graphique croisé dynamique a été généré à l'aide de la colonne *Lifecycle_Status* :

![Statut du cycle de vie](./images/fr/statut-cycle-vie.png)

Celui-ci montre que 75 % des appareils sont *En service*, tandis que 13 % sont en *Fin de vie imminente*, 6 % sont en *Fin de vie* et les 6 % restants sont *Retirés du service*.