from flask import Flask,render_template,request,redirect,url_for
import os    #un module intégré de python pour  gérer les fichiers et les dossiers
import pandas #un bibliothèque python pour lire les données(fichiers excel ou csv)
import time
import matplotlib.pyplot as plt
import plotly.express as px
import pyodbc    #un bibliothèque pour connecter python avec SQL Server
#création de la connexion avec labase de données SQL Server
connexion=pyodbc.connect("DRIVER={ODBC Driver 17 for SQL Server};"   #ODBC Driver est un lien intermédiaire qui permet à python de communiquer avec sql server
                    "SERVER=localhost;"                              #nom du serveur
                    "DATABASE=DW_UVT;"                               #nom de la base de donnés crée dans sql server
                    "Trusted_Connection=yes;"                        #pour une connexion sans mot de passe sql
)
cursor=connexion.cursor()   #outil pour exécuter les requetes sql

app= Flask(__name__)                                                                            #créer une applicatioon web /initialise mon siteweb     UVTplatform= :varible qui contien mon site

EMAIL="admin@uvt.tn"
PASSWORD="Uvt@2026"

@app.route("/authentification",methods=["GET","POST"])                                          #crée la page /authentification 
def authentification():
    m=""
    if request.method=="POST":                                                                  # GET:l'utilisateur juste ouvre la page / POST:l'utilisateur clique sur le bouton envoyer
        Email=request.form["Email"]                                                             #"Email":le nom du champ dans le html 
        MotDePasse=request.form["Mot de passe"]                                                 #récupérer le mdp envoyé par l'utilisateur
        if Email!=EMAIL and MotDePasse!=PASSWORD :
            m="Email et mot de passe incorrects"
        elif Email!=EMAIL :
            m="Email est incorrect.Veuillez vérifier votre email"
        elif MotDePasse!=PASSWORD :
            m="Mot de passe est incorrect.Veuillez vérifier votre mot de passe"
        else :
            return redirect(url_for("importation"))                                              #redirect,url_for:changer page aorès une action
    return render_template("authentification.html",m=m)                                          #pour afficher les page html et le message 



                                                                                  
@app.route("/importation",methods=["GET","POST"])
def importation():
    m=""
    if request.method=="POST":                                                                            
        #vérifier si le formulaire contient un fichier
        if "fichier" not in request.files :
            m="Aucun fichier n'a été envoyé"
            return render_template("importation.html",m=m)                                             #return=sort du if
        file=request.files["fichier"]                                                                    
        #vérifier si l'utilisateur a sélectionné un fichier
        if file.filename=="":
            m="Veuillez sélectionné un fichier avant de cliquer sur Importer"
            return render_template("importation.html",m=m)                                               
        #vérifier que le fichier est exel                                 
        if not file.filename.endswith((".xlsx",".xls",".csv")) :                               #endswith:vérifie par quoi se termine le nom
            m="Veuillez importer un fichier Excel validé"
            return render_template("importation.html",m=m)                                                            
        
        #upload_folder="uploads"  créer un dossier appelé uploads ou on va stocker les fichiers                                                                                                     
        os.makedirs("uploads", exist_ok=True)                                                    #makedirs:créer le dossier uploads   exist_ok=True:si le dossier existe déjà ne pas faire d'erreur
        m="fichier téléchargé avec succès"

        uniqueFilename=f"{int(time.time())}-{file.filename}"                                       #calcule le nbr de secondes depuis 1/1/1970    {}-{}:combine 2 variables avec -
        filepath=os.path.join("uploads",uniqueFilename)                                             #crée le chemin complet ou le fichier sera enregistré
        file.save(filepath)                                                                    #enregistre le fichier envoyé par l'utilisateur dans le dossier choisi
        
        
        try:                                                                                      #éssaie d'éxécuter le code suivant si une erreur arrivr python ne bloque pas le programme
            dataframe=pandas.read_excel(filepath)                                               #lit le fichier Excel et le transforme en dattaframe(table de données)
            
            os.makedirs("temp",exist_ok=True)                                                    #crée un dossier temp ssi ce dossier n'existe pas déja
            dataframe.to_pickle("temp/dataframe.pkl")                                            #to_pickle:sauvegarde dataframe danc ce chemin (temp/dataframe.pkl) cad dans le dossier temps dans le fichier nommé dataframe.pkl
            
            return redirect(url_for("nettoyage"))
        except Exception as e :                                                                 #si un erreur arrive dans le try(exp:fichier pas excel)     e:nom du veriable repmlace Exceptation
            m=f"Erreur lors de la lecture :{e}"                                                  #f:permet de créer une une chaine avec variable
    return render_template("importation.html",m=m)
    



@app.route("/nettoyage",methods=["GET","POST"])
def nettoyage():
    
    m=""
    corrections=[]                                                                                                                          #liste pour stocker les modificatios

    try:
        dataframe =pandas.read_pickle("temp/dataframe.pkl")                                                                                  #charge la dataframe exact que j'ai sauvegarder dans le def importation
    except FileNotFoundError :
        m="Aucun fichier importé.Veuillez d'abord importer un fichier Excel"
        return render_template("nettoyage.html",m=m)
    
    df=dataframe.copy()                                                                                                                     #créer une copie du data frame pour ne pas modifier directement l'original
                                                                                                          
    df["Université"] = df["Université"].fillna("").astype(str).str.strip()
    df["Etablissement"] = df["Etablissement"].fillna("").astype(str).str.strip()
    
    doublons = df[df.duplicated(keep="first")]
    for d in doublons.index:
        corrections.append({"ligne": d+1 ,"colonne": "Ligne complète","erreur": "Doublon détecté","correction": "Ligne supprimée"})
    df=df.drop_duplicates().reset_index(drop=True)
    
    colonnes_num={"Nombre d'étudiants","Nombre d'enseignants","Nombre de cours"}                                                                                                 #ignorer ces colonnes
    
    for col in colonnes_num:                                                                                                                      #row[]:récupère la valeur de la cellule
        df[col] = df[col].astype(str).str.replace(",", ".", regex=False).str.strip()    
        for l, val in df[col].items():    
            if pandas.isna(val) or str(val).strip()=="":                                                                                    # pandas.isna(valeur) : vérifier si la valeur est vide (nan)
                df.at[l,col]=0                                                                                                              #.at[]:méthode pour accéder à une cellul+e précise
                corrections.append({"ligne": l+1 ,"colonne":col ,"erreur": "Valeur manquante" ,"correction":"Remplacée par 0"})
                continue
            
            try:
                v=float(val)
                v=abs(v)
                v=round(v)

                if v>10000:
                    df.at[l,col]=0
                    corrections.append({"ligne": l+1 ,"colonne": col ,"erreur": v ,"correction":"Valeur aberrante remplacée par 0"})
                else:
                    df.at[l,col]=int(v)
                #si la modification est réalisable
                    if str(val)!=str(v):
                        corrections.append({"ligne": l+1 ,"colonne": col ,"erreur": val ,"correction":v})
                
            except:
                    df.at[l,col]=0
                    corrections.append({"ligne": l+1 ,"colonne": col ,"erreur": val ,"correction":"Remplacée par 0"})                                

    os.makedirs("temp",exist_ok=True)
    df.to_pickle("temp/dataframeCorrigé.pkl")        
    
    table_html = df.to_html(classes="table", index=False)

    cursor.execute("DELETE FROM faits_statiques")                                                                                              #suppprime les données de la table pour éviter les doublons
    cursor.execute("DELETE FROM dim_etablissement")
    cursor.execute("DELETE FROM dim_universite")
    connexion.commit()                                                                                                                          #valider la suppression
    
    universites = df["Université"].unique()
    for uni in universites:
        if uni != "":
            cursor.execute("INSERT INTO dim_universite(nom_uni) VALUES(?)",uni)  
    connexion.commit()
    
    etabs= df[["Etablissement","Université"]].drop_duplicates()
    for j, row in etabs.iterrows():
        etab =row["Etablissement"]
        uni =row["Université"]
        if etab == "" or uni == "":
            continue
        cursor.execute("""
        INSERT INTO dim_etablissement(nom_etab,id_uni)
        VALUES(
            ?,
            (SELECT id_uni FROM dim_universite WHERE nom_uni=?)
        )
    """, etab, uni)  
    connexion.commit()
    
    for k, row in df.iterrows():
        cursor.execute("""
        INSERT INTO faits_statiques(
            id_etab,
            nbr_etudiants,
            nbr_enseignants,
            nbr_cours
        )
        VALUES(
            (SELECT id_etab FROM dim_etablissement WHERE nom_etab=?),
            ?, ?, ?
        )
        """,row["Etablissement"],int(row["Nombre d'étudiants"]),int(row["Nombre d'enseignants"]),int(row["Nombre de cours"]))
    connexion.commit()
   
    return render_template("nettoyage.html",corrections=corrections,dataframeCorrigé=df,table_html=table_html,m=m)


@app.route("/dashboard", methods=["GET", "POST"])
def dashboard():
    m=""
    try:
        ma_requete_sql="""SELECT f.nbr_etudiants,f.nbr_enseignants,f.nbr_cours,u.nom_uni AS Université,e.nom_etab AS Etablissement
        FROM faits_statiques f
        JOIN dim_etablissement e ON f.id_etab=e.id_etab 
        JOIN dim_universite u ON e.id_uni=u.id_uni
        """
        dataframe=pandas.read_sql(ma_requete_sql,connexion)
    except Exception :
        m="Erreur de connexion SQL"
        return render_template("dashboard.html",m=m)
      
    
    # Calcul des indicateurs clés de performance (KPI)
    nbr_totale_universites=dataframe["Université"].nunique()                                #nunique():calcule somme d'entités distinctes existent
    nbr_totale_etablissements=dataframe["Etablissement"].nunique()
    nbr_totale_cours=dataframe["nbr_cours"].sum()                                           #addiition de toutes les valeurs numériques
    nbr_totale_etudiants=dataframe["nbr_etudiants"].sum()
    nbr_totale_enseignants=dataframe["nbr_enseignants"].sum()


    def abreviation(nom):
        nom=nom.strip()
        mots=nom.split()

        code=""
        for mot in mots :
            if mot[0].isupper():
                code=code+mot[0]
        return code
    
    
    
    dataframe_universités=dataframe.groupby("Université")[["nbr_etudiants","nbr_enseignants","nbr_cours"]].sum().reset_index()  #groupe par catégorie(les catégories des université) et additionne les valeurs numériques de chaque catégorie /dans pandas les index sont la liste des universités cda index est la 1ère colonne qu'elle est dans notre cas Université
    dataframe_universités["abreviation_uni"]=dataframe_universités["Université"].apply(abreviation)

    fig1 = px.bar(                                       #créer un graphique en barres
        dataframe_universités,                           #la dataframe groupée
        x="abreviation_uni",                   
        y="nbr_etudiants",                          #l'axe y = nombre d'étudiants
        hover_data={
            "Université":True,
            "nbr_etudiants":True,
            "abreviation_uni":False

        },
        labels={
            "nbr_etudiants":"Nombre d'étudiants",
            "Université":"Université"
        }    
    )

    fig1.update_layout(                                  #.update_layout : sert à modifier l'apparence générale
        plot_bgcolor="#fffbf4",                        #plot_bgcolor : fond à l'intérieur du graphe
        paper_bgcolor="#fffbf4",                       #paper_bgcolor : fond à l'extérieur du graphe
        font=dict(color="#6c7e87"),                    #change la couleur du texte
        xaxis_tickangle=0,                            
        width=500,
        height=500,
        xaxis_title="Université",
        yaxis_title="Nombre d'étudiants",
        xaxis_title_font=dict(size=14),
        yaxis_title_font=dict(size=14),
        xaxis=dict(tickfont=dict(size=11)),
        yaxis=dict(tickfont=dict(size=11))
    )



    fig1.update_traces(                                  #update_traces : modifie les éléments du graphe
        marker_color="#4F81BD",                               #marker_color : couleur des barres
        marker_line_width=1
    )   

    

    graph1 = fig1.to_html(full_html=False)               #si je mets full_html=True plotly crée une page html complète avec false il donne juste le graphe pas toute une page

    fig2 = px.bar(        
        dataframe_universités,                                                          
        x="abreviation_uni",                   
        y="nbr_cours",
        hover_data={
            "Université":True,
            "nbr_cours":True,
            "abreviation_uni":False

        },
        labels={
            "nbr_cours":"Nombre de cours",
            "Université":"Université"
        }                         
    )

    fig2.update_layout(                                  
        plot_bgcolor="#fffbf4",                        
        paper_bgcolor="#fffbf4",                       
        font=dict(color="#6c7e87"),                  
        title=dict(x=0.5),  
        xaxis_tickangle=0,
        width=500,
        height=500,
        xaxis_title="Université",
        yaxis_title="Nombre de cours",
        xaxis_title_font=dict(size=14),
        yaxis_title_font=dict(size=14),
        xaxis=dict(tickfont=dict(size=11)),
        yaxis=dict(tickfont=dict(size=11))                           
    )

    fig2.update_traces(                                 
        marker_color="#4F81BD",                         
        marker_line_width=1                        
    )  
      

    graph2 = fig2.to_html(full_html=False)


    dataframe_établissements=dataframe.groupby("Etablissement")[["nbr_etudiants", "nbr_cours"]].sum().reset_index()
    dataframe_établissements["abreviation_etab"]=dataframe_établissements["Etablissement"].apply(abreviation)
    top_étab_cours=dataframe_établissements.sort_values(by="nbr_cours",ascending=False).head(10)   #sort_values():trie les valeurs  ascending=False:du plus grand au plus petit  head(10):prend les premières 10 lignes
    top_étab_étudiants=dataframe_établissements.sort_values(by="nbr_etudiants",ascending=False).head(10)

    top_étab_cours = top_étab_cours.sort_values(by="nbr_cours",ascending=True)
    top_étab_étudiants=top_étab_étudiants.sort_values(by="nbr_etudiants",ascending=True)

    fig3 = px.bar(
        top_étab_cours,
        orientation='h',
        y="abreviation_etab",                          #les 10 top établissements
        x="nbr_cours",                         #les 10 valeurs correspandantes
        hover_data={
            "Etablissement":True,
            "nbr_cours":True,
            "abreviation_etab":False

        },
        labels={
            "nbr_cours":"Nombre de cours",
            "Etablissement":"Établissement"
        }
    )


    fig3.update_layout(
        plot_bgcolor="#fffbf4",
        paper_bgcolor="#fffbf4",
        font=dict(color="#6c7e87"),
        title=dict(x=0.5),
        xaxis_tickangle=0,
        width=500,
        height=425,
        yaxis_title="Établissement",
        xaxis_title="Nombre de cours",
        xaxis_title_font=dict(size=14),
        yaxis_title_font=dict(size=14),
        xaxis=dict(tickfont=dict(size=11)),
        yaxis=dict(tickfont=dict(size=11))
    )

    fig3.update_traces(
        marker_color="#2E8B57",                         
        marker_line_width=1 
    )
    

    graph3 = fig3.to_html(full_html=False)


    fig4 = px.bar(
        top_étab_étudiants,
        orientation='h',
        y="abreviation_etab",
        x="nbr_etudiants",
        hover_data={
            "Etablissement":True,
            "nbr_etudiants":True,
            "abreviation_etab":False

        },
        labels={
            "nbr_etudiants":"Nombre d'étudiants",
            "Etablissement":"Établissement"
        } 
    )

    fig4.update_layout(
        plot_bgcolor="#fffbf4",
        paper_bgcolor="#fffbf4",
        font=dict(color="#6c7e87"),
        title=dict(x=0.5),
        xaxis_tickangle=0,
        width=500,
        height=425,
        yaxis_title="Établissement",
        xaxis_title="Nombre d'étudiants",
        xaxis_title_font=dict(size=14),
        yaxis_title_font=dict(size=14),
        xaxis=dict(tickfont=dict(size=11)),
        yaxis=dict(tickfont=dict(size=11))
        
    )

    fig4.update_traces(
        marker_color="#2E8B57",                         
        marker_line_width=1 
    )
    

    graph4 = fig4.to_html(full_html=False)
    
    dataframe_établissements_clean= dataframe_établissements[(dataframe_établissements["nbr_cours"] > 0) &(dataframe_établissements["nbr_etudiants"] > 0)]
    buttom_étab_cours=dataframe_établissements_clean.sort_values(by="nbr_cours",ascending=True).head(10)   
    buttom_étab_étudiants=dataframe_établissements_clean.sort_values(by="nbr_etudiants",ascending=True).head(10)

    buttom_étab_cours=buttom_étab_cours.sort_values(by="nbr_cours",ascending=False)
    buttom_étab_étudiants=buttom_étab_étudiants.sort_values(by="nbr_etudiants",ascending=False)
    
    fig5 = px.bar(
        buttom_étab_cours,
        orientation='h',
        y="abreviation_etab",                          
        x="nbr_cours",                         
        hover_data={
            "Etablissement":True,
            "nbr_cours":True,
            "abreviation_etab":False

        },
        labels={
            "nbr_cours":"Nombre de cours",
            "Etablissement":"Établissement"
        } 
    )

    fig5.update_layout(
        plot_bgcolor="#fffbf4",
        paper_bgcolor="#fffbf4",
        font=dict(color="#6c7e87"),
        title=dict(x=0.5),
        xaxis_tickangle=0,
        width=500,
        height=425,
        yaxis_title="Établissement",
        xaxis_title="Nombre de cours",
        xaxis_title_font=dict(size=14),
        yaxis_title_font=dict(size=14),
        xaxis=dict(tickfont=dict(size=11)),
        yaxis=dict(tickfont=dict(size=11))
    )

    fig5.update_traces(
        marker_color="#C75B5B",                         
        marker_line_width=1 
    )
    

    graph5 = fig5.to_html(full_html=False)


    fig6 = px.bar(
        buttom_étab_étudiants,
        orientation='h',
        y="abreviation_etab",
        x="nbr_etudiants",
        hover_data={
            "Etablissement":True,
            "nbr_etudiants":True,
            "abreviation_etab":False

        },
        labels={
            "nbr_etudiants":"Nombre d'étudiants",
            "Etablissement":"Établissement"
        } 
    )

    fig6.update_layout(
        plot_bgcolor="#fffbf4",
        paper_bgcolor="#fffbf4",
        font=dict(color="#6c7e87"),
        title=dict(x=0.5),
        xaxis_tickangle=0,
        width=500,
        height=400,
        yaxis_title="Établissement",
        xaxis_title="Nombre d'étudiants",
        xaxis_title_font=dict(size=14),
        yaxis_title_font=dict(size=14),
        xaxis=dict(tickfont=dict(size=11)),
        yaxis=dict(tickfont=dict(size=11))
        
    )

    fig6.update_traces(
        marker_color="#C75B5B",                         
        marker_line_width=1 
    )
    

    graph6 = fig6.to_html(full_html=False)


    graph_ratio = None
    titre = ""
    valeurs=[]

    if request.method == "POST":
        université_choisie = request.form.get("universités")         #récupérer l'université choisie par l'utilisateur
        indicateur_choisie = request.form.get("indicateurs")

        dataframe_universités= dataframe[dataframe["Université"] == université_choisie]    #filtrer pour l'université choisie


        labels = dataframe_universités["Etablissement"]

        if indicateur_choisie == "ratio_étudiant_enseignant":
            valeurs = dataframe_universités["nbr_etudiants"] / dataframe_universités["nbr_enseignants"].replace(0,1)
            titre = f"Ratio étudiants / enseignants - {université_choisie}"

        elif indicateur_choisie == "ratio_étudiant_cours":
            valeurs = dataframe_universités["nbr_etudiants"] / dataframe_universités["nbr_cours"].replace(0,1)
            titre = f"Ratio étudiants / cours - {université_choisie}"
        

        fig_ratio = px.pie(       #créer un graphique en camembert
            names=labels,         #définit les étiquettes de chaque portion du camembert ici sont les noms des établissements affichés sur chaque portion(labels = df_uni["Etablissement"])
            values=valeurs,
            title=titre
        )

        fig_ratio.update_layout(
            plot_bgcolor="#fffbf4",
            paper_bgcolor="#fffbf4",
            
        )

        graph_ratio = fig_ratio.to_html(full_html=False)


    return render_template(
        "dashboard.html",
        nbr_totale_universites=nbr_totale_universites,
        nbr_totale_etablissements=nbr_totale_etablissements,
        nbr_totale_etudiants=nbr_totale_etudiants,
        nbr_totale_enseignants=nbr_totale_enseignants,
        nbr_totale_cours=nbr_totale_cours,
        universités=dataframe["Université"].unique(),    #unique():retourne la liste des valeurs distinctes d'une colonne sous forme de tableau
        graph1=graph1,
        graph2=graph2,
        graph3=graph3,
        graph4=graph4,
        graph5=graph5,
        graph6=graph6,
        graph_ratio=graph_ratio,
        titre=titre,
        valeurs=valeurs
    )

if __name__=="__main__":
    app.run(debug=True)

    











        
       

