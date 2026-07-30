"""
Excel-to-Prolog Wrapper

Reads lexical information from an Excel workbook and generates
Prolog lexicon files.

Author: Gabriela Quiñones Gonzalez
Date: July 14, 2026
"""

import pandas as pd
from pathlib import Path
import re

def atom(value):
    value = str(value).strip()
    value = value.replace("’", "'")
    value = value.replace("‘", "'")
    if value == "_":
        return "_"
    elif re.match(r'^[a-z][a-zA-Z0-9_]*$', value):
        return value

    value = value.replace("'", "''")
    return f"'{value}'"

def write_unique(file_handle, fact, seen_set):
    if fact not in seen_set:
        file_handle.write(fact)
        seen_set.add(fact)

def list(value):
    value = str(value).strip()
    value = value.strip("[]")

    values = [atom(v.strip()) for v in value.split(",")]

    return ",".join(values)

def wrapper (df, sheet_name):
    df = pd.read_excel(df, sheet_name= sheet_name)
    df = df.sort_values(by = "Lexical_Item") # Orders the words by alphabetical order in the prolog file
    df = df.fillna("_") # All information that is missing gets replaced by _

    # Nouns
    if sheet_name == "Nouns":
        # These are the paths for the output files that will eventually become prolog files containing the information from the lexicon.
        noun_folder = Path("outputs") / "Nouns"
        seen = {
        "TR": set(),
        "nR": set(), 
        "phi": set(),
        "category": set(),
        "class": set(),
        "subclass": set(),
        "animate": set(),
        "definite": set(),
        "count_mass": set(),
        "corpus": set(),
        "sentences": set()
    }
        # These are the file names.
        with open(noun_folder / "θR.prolog", "w", encoding= "utf-8") as f, \
            open(noun_folder / "nR.prolog", "w", encoding= "utf-8") as f1, \
            open(noun_folder / "num.prolog","w", encoding= "utf-8") as f2, \
            open(noun_folder / "category.prolog", "w", encoding= "utf-8") as f3, \
            open(noun_folder / "class.prolog", "w", encoding= "utf-8") as f4, \
            open(noun_folder / "sub_class.prolog", "w", encoding= "utf-8") as f5, \
            open(noun_folder / "animate.prolog", "w", encoding= "utf-8") as f6, \
            open(noun_folder / "definite.prolog", "w", encoding= "utf-8") as f7, \
            open(noun_folder / "count_mass.prolog", "w", encoding= "utf-8") as f8,\
            open(noun_folder / "corpus_tag.prolog", "w", encoding= "utf-8") as f9, \
            open(noun_folder / "sentences.txt", "w", encoding= "utf-8") as f10:
        
            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item']
                corpus = row['Corpus Tag']
                phi = list(row['Phi Features'])
                category = row['Category']
                clas = row['Class']
                clas = clas.strip("[]")
                sub = row['Sub-Class']
                sub = sub.strip("[]")
                animate = row['Animate']
                animate = animate.strip("[]")
                defi = row['Definite']
                cm = row['Count/Mass']
                cm = cm.strip("[]")
                sent = row['Example sentence (optional)']
                num = row['Num']
                num = num.strip("[]")
                fact = (
                    f"θR('{lexical_item}').\n" 
                )
                write_unique(f, fact, seen["TR"])
                # It creates the prolog fact that has the predicate theta R (or θR) along with the noun as the argument. 

                fact1 = (
                    f"nR('{lexical_item}', θ).\n" 
                )
                write_unique(f1, fact1, seen["nR"])
                # It creates the prolog fact that has the predicate "nR" along with the noun as the argument. 

                if num == 'SG':
                    fact2 = (
                    f"num('{lexical_item}',{num}) :- !, SG = sg. %{phi} \n" 
                    )
                    write_unique(f2, fact2, seen["phi"])

                if num == "PL":
                    fact2 = (
                    f"num('{lexical_item}',{num}) :- !, PL = pl. %{phi} \n"
                    )
                    write_unique(f2, fact2, seen["phi"])
                    # The lex.prolog file contains a function that determines the number of noun, but I followed the format of the example statements and created one for each noun.
                    

                fact3 = (
                    f"category('{lexical_item}','{category}'). \n"
                )
                write_unique(f3, fact3, seen["category"])
                # This creates a prolog fact that identifies the category of the noun (such as if it is Big-N).
                # This fact has the predicate "category", along with the noun and the category it corresponds to as arguments. 
                
                if clas == "common":
                    fact4 = (
                        f"common('{lexical_item}'). \n"
                    )
                    write_unique(f4, fact4, seen["class"])
                
                if clas == "proper":
                    fact4 = (
                        f"proper('{lexical_item}'). \n"
                    )
                    write_unique(f4, fact4, seen["class"])
                # These codes create prolog facts for the class column of the excel file titled "Lexicon". 
                # If the noun is a proper noun, a predicate named "proper" is created, along with including the noun as the argument. 
                # If the noun is a common noun, a predicate named "common" is created, along with including the noun as the argument.

                fact5 = (
                    f"subclass('{lexical_item}',{sub}). \n"
                )
                write_unique(f5, fact5, seen["subclass"])
                # These codes create prolog facts for the subclass column of the excel file titled "Lexicon". 
                # These facts includes the predicate "subclass", along with the noun and the subclass category the noun belongs to as arguments. 

                if animate == "+animate":
                    fact6 = (
                        f"animate('{lexical_item}'). \n"
                    )
                    write_unique(f6, fact6, seen["animate"])
                    # If the noun has the characteristic +animate, it gets added to this file with the predicate "animate" and the noun as the argument. 

                if defi == "[+definite]":
                    fact7 = (
                        f"definite('{lexical_item}'). \n"
                    )
                    write_unique(f7, fact7, seen["definite"])
                    #If the noun has the characteristic +definite, it gets added to this file with the predicate "definite" and the noun as the argument. 

                if cm == "count":
                    fact8 = (
                        f"count('{lexical_item}'). \n"
                    )
                    write_unique(f8, fact8, seen["count_mass"])

                if cm == "mass":
                    fact8 = (
                        f"mass('{lexical_item}'). \n"
                    )
                    write_unique(f8, fact8, seen["count_mass"])
                # These codes create prolog facts for the count/mass column of the excel file titled "Lexicon". 
                # If the noun is a count noun, a predicate named "count" is created, along with the noun as the argument. 
                # If the noun is a mass noun, a predicate named "mass" is created, along with the corresponding noun as the argument.


                fact9 = (
                    f"corpus_tag('{lexical_item}','{corpus}'). \n"
                )
                write_unique(f9, fact9, seen["corpus"])
                # This code creates prolog facts that identify the corpus tag for each noun. 
                # This fact would have "corpus_tag" as the predicate, along with the noun and the corresponding corpus tag as the arguments. 

                fact10 = (
                    f"{sent} \n"
                )
                write_unique(f10, fact10, seen["sentences"])
                # This file includes example sentences for the syntatic category. 


    # Adjectives
    elif sheet_name == "Adjectives":
        # These are the paths for the output files that will eventually become prolog files containing the information from the lexicon.
        adj_folder = Path("outputs") / "Adjectives"
        seen = {
        "aR": set(),
        "ar2": set(),
        "c_select": set(),
        "theta": set(),
        "degree": set(),
        "corpus": set(),
        "category": set(),
        "sentences": set()
        }
        # These are the file names.
        with open(adj_folder / "aR.prolog", "w", encoding= "utf-8") as f1, \
            open(adj_folder / "ar2.prolog", "w", encoding= "utf-8") as f2, \
            open(adj_folder / "c_selection.prolog", "w", encoding= "utf-8") as f3, \
            open(adj_folder / "theta_grid.prolog", "w", encoding= "utf-8") as f4, \
            open(adj_folder / "degree.prolog", "w", encoding= "utf-8") as f5, \
            open(adj_folder / "corpus_tag.prolog", "w", encoding= "utf-8") as f6, \
            open(adj_folder / "category.prolog", "w", encoding= "utf-8") as f7, \
            open(adj_folder / "sentences.txt", "w", encoding= "utf-8") as f8:
            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item'].lower()
                corpus = row['Corpus Tag']
                cate = row['Category']
                c = row['C-Selection']
                c = c.strip("[]")
                theta = row['Theta Grid']
                theta = theta.strip("[]")
                degree = row['Degree']
                degree = degree.strip("[]")
                sent = row['Example sentence (optional)']

                fact1 = (
                    f"aR('{lexical_item}',θ).\n"
                )
                write_unique(f1, fact1, seen["aR"])
                # This creates the prolog fact that has the predicate "aR" along with the adjective and a theta (θ) as the argument. 

                fact2 = (
                    f"aR('{lexical_item}',v+_).\n"
                )
                write_unique(f2, fact2, seen["ar2"])
                # This creates the prolog fact that has the predicate "aR" along with the adjective and the symbol "v+_" as the argument. 

                fact3 = (
                    f"c_selection('{lexical_item}','{c}').\n"
                )
                write_unique(f3, fact3, seen["c_select"])
                # These codes create prolog facts for the c-selection column of the excel file titled "Lexicon". 
                # These fact includes the predicate "c_selection", along with the adjective and the C-Selection category the adjective belongs to as the arguments. 

                fact4 = (
                    f"theta_grid('{lexical_item}',{theta}).\n"
                )
                write_unique(f4, fact4, seen["theta"])
                # These codes create prolog facts for the theta column of the excel file titled "Lexicon". 
                # These facts includes the predicate "theta_grid", along with the adjective and the theta category the adjective belongs to as the arguments. 

                fact5 = (
                    f"degree('{lexical_item}', {degree}). \n"
                )
                write_unique(f5, fact5, seen["degree"])
                # These codes create prolog facts for the degree column of the excel file titled "Lexicon". 
                # These facts includes the predicate "theta", along with the adjective and the theta category the adjective belongs to as the arguments. 

                fact6 = (
                    f"corpus('{lexical_item}','{corpus}').\n"
                )
                write_unique(f6, fact6, seen["corpus"])
                # These codes create prolog facts for the corpus column of the excel file titled "Lexicon". 
                # These facts includes the predicate "corpus", along with the adjective and the corpus category the adjective belongs to as the arguments. 

                fact7 = (
                    f"category('{lexical_item}','{cate}').\n"
                )
                write_unique(f7, fact7, seen["category"])
                # These codes creates a prolog fact that identifies the category of the word.
                # the fact has the predicate "category", along with the adjective and the category it corresponds to as the arguments. 

                fact8 = (
                    f"{sent} \n"
                )
                write_unique(f8, fact8, seen["sentences"])
                # This file includes example sentences for the syntatic category. 


    
    # Verbs
    elif sheet_name == "Verbs":
        # These are the paths for the output files that will eventually become prolog files containing the information from the lexicon.
        verb_folder = Path("outputs") / "Verbs"
        seen = {
        "vR": set(),
        "category": set(),
        "c_select": set(),
        "theta": set(),
        "case": set(),
        "corpus": set(),
        "sent": set()
        }
        # These are the file names.
        with open(verb_folder / "verbs.prolog", "w", encoding= "utf-8") as f, \
            open(verb_folder / "category.prolog", "w", encoding= "utf-8") as f2, \
            open(verb_folder / "c_selection.prolog", "w", encoding= "utf-8") as f3, \
            open(verb_folder / "theta-grid.prolog", "w", encoding= "utf-8") as f4, \
            open(verb_folder / "case.prolog", "w", encoding= "utf-8") as f5, \
            open(verb_folder / "corpus_tag.prolog", "w", encoding= "utf-8") as f6, \
            open(verb_folder / "sentence.txt", "w", encoding= "utf-8") as f7:

            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item'].lower()
                trans = row['Transitiveness']
                cate = row["Category"]

                c_select = row['C-Selection']
                c_select = c_select.strip("[]")
                for c in c_select.split(","):
                    c = c.strip()
                    fact3 = (
                    f"c_selection,('{lexical_item}','{c}').\n"
                    )
                    write_unique(f3, fact3, seen["c_select"])
                # These codes create prolog facts for the c-selection column of the excel file titled "Lexicon". 
                # These fact includes the predicate "c_selection", along with the verb and the C-Selection category the verb belongs to as the arguments. 

                theta = row['Theta Grid']
                theta = theta.strip("[]").lower()
                for t in theta.split(","):
                    t = t.strip()
                    fact4 = (
                    f"theta_grid('{lexical_item}',{t}).\n"
                    )
                    write_unique(f4, fact4, seen["theta"])
                # These codes create prolog facts for the theta column of the excel file titled "Lexicon". 
                # These facts includes the predicate "theta", along with the verb and the theta category the verb belongs to. 

                case = row['Case']
                sent = row['Example sentence (optional)']
                corpus = row['Corpus Tag']

                if trans == 'trans':
                    fact = (
                        f"vR('{lexical_item}', v:'{lexical_item}':θ, θ).\n"
                    )
                    write_unique(f, fact, seen["vR"])

                else:
                    fact = (
                        f"vR('{lexical_item}', v:'{lexical_item}':θ, ø).\n"
                    )
                    write_unique(f, fact, seen["vR"])
                
                # This creates the prolog fact for the verb, stating if the verb is transitive or intransitive. 
                # If the verb is transitive, the fact would contain the argument: θ, θ.
                # If the verb is intransitive, the fact would contain the argument: θ, ø.

                fact2 = (
                    f"category('{lexical_item}','{cate}').\n"
                )
                write_unique(f2, fact2, seen["category"])
                # It creates a prolog fact that identifies the category of the word.
                # This fact has the predicate "category", along with the verb and the category it corresponds to as the argument. 

                fact5 = (
                    f"caseR('{lexical_item}',{case}).\n"
                )
                write_unique(f5, fact5, seen["case"])
                # These codes create prolog facts for the corpus "Case" of the excel file titled "Lexicon". 
                # These facts includes the predicate "caseR", along with the verb and the case category the verb belongs to as the argument. 

                fact6 = (
                    f"corpus('{lexical_item}','{corpus}').\n"
                )
                write_unique(f6, fact6, seen["corpus"])
                # These codes create prolog facts for the corpus column of the excel file titled "Lexicon". 
                # These facts includes the predicate "corpus", along with the verb and the corpus category the verb belongs to as the argument. 

                fact7 = (
                    f"{sent}\n"
                )
                write_unique(f7, fact7, seen["sent"])
                # This file includes example sentences for the syntatic category. 


    # Prepositions 
    elif sheet_name == "Prepositions":
        # These are the paths for the output files that will eventually become prolog files containing the information from the lexicon.
        prep_folder = Path("outputs") / "Prepositions"
        seen = {
        "pR": set(),
        "c_select": set(),
        "theta": set(),
        "case": set(),
        "sent": set(),
        "cate": set()
        }
        # These are the file names.
        with open(prep_folder / "pR.prolog", "w", encoding= "utf-8") as f, \
            open(prep_folder / "c_selection.prolog", "w", encoding= "utf-8") as f2,\
            open(prep_folder / "theta_grid.prolog", "w", encoding= "utf-8") as f3, \
            open(prep_folder / "caseR.prolog", "w", encoding= "utf-8") as f4, \
            open(prep_folder / "sentence.txt", "w", encoding= "utf-8") as f5, \
            open(prep_folder / "category.prolog", "w", encoding= "utf-8")as f6:


            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item'].lower()
                c = row['C-Selection']
                c = c.strip("[]")
                theta = row['Theta Grid'].lower()
                for t in theta.split("/"):
                    t = t.strip()
                    fact3 = (
                    f"theta_grid('{lexical_item}','{t}').\n"
                    )
                    write_unique(f3, fact3, seen["theta"])
                case = row['Case']
                case = case.strip("[]")
                sent = row['Example sentence (optional)']
                cate = row['Category']

                fact = (
                    f"pR('{lexical_item}',θ,v+_).\n"
                )
                write_unique(f, fact, seen["pR"])
                # It creates the prolog fact that has the predicate "pR" along with the preposition, a theta symbol (θ) and the symbol "v+_" as the argument. 
            

                fact2 = (
                    f"c_selection('{lexical_item}','{c}').\n"
                )
                write_unique(f2, fact2, seen["c_select"])
                # These codes create prolog facts for the c-selection column of the excel file titled "Lexicon". 
                # These fact includes the predicate "c_selection", along with the preposition and the C-Selection category the preposition belongs to as the argument. 

                fact4 = (
                    f"caseR('{lexical_item}',{case}).\n"
                )
                write_unique(f4, fact4, seen["case"])
                # These codes create prolog facts for the corpus "Case" of the excel file titled "Lexicon". 
                # These facts includes the predicate "caseR", along with the preposition and the case category the preposition belongs to as the argument. 
                
                fact5 = (
                    f"{sent}\n"
                )
                write_unique(f5, fact5, seen["sent"])
                # This file includes example sentences for the syntatic category. 

                fact6 = (
                    f"category('{lexical_item}','{cate}').\n"
                )
                write_unique(f6, fact6, seen["cate"])
                # It creates a prolog fact that identifies the category of the word.
                # the fact has the predicate "category", along with the preposition and the category it corresponds to. 
                


    # Adverbs
    elif sheet_name == "Adverbs":
        # These are the paths for the output files that will eventually become prolog files containing the information from the lexicon.
        adv_folder = Path("outputs") / "Adverbs"
        seen = {
        "adv": set(),
        "neg": set(),
        "time": set(),
        "corpus": set(),
        "sent": set()
        }
        # These are the file names.
        with open(adv_folder / "advWord.prolog", "w", encoding= "utf-8") as f, \
            open(adv_folder / "negation.prolog", "w", encoding= "utf-8") as f2, \
            open(adv_folder / "time.prolog", "w", encoding= "utf-8") as f3, \
            open(adv_folder / "corpus_tag.prolog", "w", encoding= "utf-8") as f4, \
            open(adv_folder / "sentences.txt", "w", encoding= "utf-8") as f5:

            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item'].lower()
                neg = row['Negation'].lower()
                time = row['Time'].lower()
                sent = row['Example sentence (optional)']
                corpus = row['Corpus Tag']

                fact = (
                    f"advWord({lexical_item},v+_).\n"
                )
                write_unique(f, fact, seen["adv"])
                # It creates the prolog fact that has the predicate "advWord" along with the adverb and the symbol "v+_" as the argument. 

                if neg == "yes":
                    fact2 = (
                        f"negation({lexical_item}).\n"
                    )
                    write_unique(f2, fact2, seen["neg"])
                    # If the adverb has the characteristic of negation (as demostrated by a yes in the Negation column), it gets added to this file with the predicate "negation" and the adverb as the argument. 

                fact3 = (
                    f"time({lexical_item},{time}).\n"
                )
                write_unique(f3, fact3, seen["time"])
                # It creates a prolog fact that identifies the time of the word.
                # This fact has the predicate "time", along with the word as a fact and the time category it corresponds to as the argument. 
                

                fact4 = (
                    f"corpus({lexical_item},'{corpus}').\n"
                )
                write_unique(f4, fact4, seen["corpus"])
                # These codes create prolog facts for the corpus column of the excel file titled "Lexicon". 
                # These facts includes the predicate "corpus", along with the adverb and the corpus category the adverb belongs to. 


                fact5 = (
                    f"{sent}\n"
                )
                write_unique(f5, fact5, seen["sent"])
                # This file includes example sentences for the syntatic category. 


    # Determiners 
    elif sheet_name == "Determiners":
        # These are the paths for the output files that will eventually become prolog files containing the information from the lexicon.
        det_folder = Path("outputs") / "Determiners"
        seen = {
        "det": set(),
        "c_select": set(),
        "phi": set(),
        "sub": set(),
        "poss": set(),
        "personal": set(),
        "dem": set(),
        "q": set(),
        "i": set(),
        "count": set(),
        "def": set(),
        "case": set(),
        "sent": set(),
        "corpus": set(),
        "cate": set()
        }
        # These are the file names.
        with open(det_folder / "det.prolog", "w", encoding= "utf-8") as f, \
            open(det_folder / "c_selection.prolog", "w", encoding= "utf-8") as f2, \
            open(det_folder / "subcategory.prolog", "w", encoding= "utf-8") as f4, \
            open(det_folder / "possesive.prolog", "w", encoding= "utf-8") as f5, \
            open(det_folder / "personal.prolog", "w", encoding= "utf-8") as f6, \
            open(det_folder / "demonstrative.prolog", "w", encoding= "utf-8") as f7, \
            open(det_folder / "quantification.prolog", "w", encoding= "utf-8") as f8, \
            open(det_folder / "interrogative.prolog", "w", encoding= "utf-8") as f9, \
            open(det_folder / "countable.prolog", "w", encoding= "utf-8") as f10, \
            open(det_folder / "definiteness.prolog", "w", encoding= "utf-8") as f11, \
            open(det_folder / "caseR.prolog", "w", encoding= "utf-8") as f12, \
            open(det_folder / "sentence.txt", "w", encoding= "utf-8") as f13, \
            open(det_folder / "corpus_tag.prolog", "w", encoding= "utf-8") as f14, \
            open(det_folder / "category.prolog", "w", encoding= "utf-8") as f15:


            for _, row in df.iterrows():
                lexical_item = atom(row['Lexical_Item'].lower())
                gen = row['Gen'].lower()
                c = row['C-Selection']
                phi = list(row['Phi Features'])
                poss = row['Possesive'].lower()
                per = row['Personal'].lower()
                dem = row['Demonstrative'].lower()
                quan = row['Quantification'].lower()
                int = row['Interrogative'].lower()
                count = row['Countable'].lower()
                definit = row['Definiteness']
                definit = definit.strip('[]')

                sent = row['Example sentence (optional)']
                cate = row['Category']
                corpus = row['Corpus Tag']
                for cor in corpus.split("/"):
                    cor = cor.strip()
                    fact14 = (
                    f"corpus_tag({lexical_item},'{cor}').\n"
                    )
                    write_unique(f14, fact14, seen["corpus"])
                    # These codes create prolog facts for the corpus column of the excel file titled "Lexicon". 
                    # These facts includes the predicate "corpus_tag", along with the determiner and the corpus category the determiner belongs to as the argument. 

                cases = row['Case']
                cases = cases.strip("[]")
                for case in cases.split(","):
                    case = case.strip()
                    fact12 = (
                    f"caseR({lexical_item},{case}).\n"
                    )
                    write_unique(f12, fact12, seen["case"])
                    # These codes create prolog facts for the corpus "Case" of the excel file titled "Lexicon". 
                    # These facts includes the predicate "caseR", along with the determiner and the case category the determiner belongs to. 

                sub = row['Subcategory']
                sub = sub.strip('[]')
                for s in sub.split(","):
                    s = s.strip()
                    fact4 = (
                    f"subcategory({lexical_item},'{s}'). \n"
                    )
                    write_unique(f4, fact4, seen["sub"])
                    # These codes create prolog facts for the "Subcategory" column of the excel file titled "Lexicon". 
                    # These facts includes the predicate "subclass", along with the determiner and the subclass category the determiner belongs to as the arguments. 
                    

                fact = (
                    f"det({lexical_item},{gen},_). %{phi}\n"
                )
                write_unique(f, fact, seen["det"])
                # It creates the prolog fact that has the predicate det along with the determiner and the gramatical gender of the word as the arguments. 
                # If the determiner has any phi features (like pernon and number), it has been added as a comment. 

                fact2 = (
                    f"c_selection({lexical_item},'{c}'). \n"
                )
                write_unique(f2, fact2, seen["c_select"])
                # These codes create prolog facts for the "C-selection" column of the excel file titled "Lexicon". 
                # These fact includes the predicate "c_selection", along with the determiner and the C-Selection category the determiner belongs to as the arguments. 
                
                if poss == "possesive":
                    fact5 = (
                        f"possesive({lexical_item}). \n"
                    )
                    write_unique(f5, fact5, seen["poss"])
                    # If the determiner has the characteristic possesive, it gets added to this file with the predicate "possesive" and the determiner as the argument. 

                if per == "personal":
                    fact6 = (
                        f"personal({lexical_item}). \n"
                    )
                    write_unique(f6, fact6, seen["personal"])
                    # If the determiner has the characteristic personal, it gets added to this file with the predicate "personal" and the determiner as the argument. 

                if dem == "demonstrative":
                    fact7 = (
                        f"demonstrative({lexical_item}). \n"
                    )
                    write_unique(f7, fact7, seen["dem"])
                    # If the determiner has the characteristic demonstrative, it gets added to this file with the predicate "demonstrative" and the determiner as the argument. 

                if quan == "quantificational":
                    fact8 = (
                        f"quantificational({lexical_item}). \n"
                    )
                    write_unique(f8, fact8, seen["q"])
                    # If the determiner has the characteristic quantificational, it gets added to this file with the predicate "quantificational" and the determiner as the argument. 

                fact9 = (
                    f"non_interrogative({lexical_item}). \n"
                )
                write_unique(f9, fact9, seen["i"])
                # It creates the prolog fact that has the predicate "non_interrogative" along with the determiner as the argument. 

                if count == "countable":
                    fact10 = (
                        f"countable({lexical_item}). \n"
                    )
                    write_unique(f10, fact10, seen["count"])
                    # If the determiner has the characteristic countable, it gets added to this file with the predicate "countable" and the determiner as the argument. 
                
                if count == "uncountable":
                    fact10 = (
                        f"uncountable({lexical_item}). \n"
                    )
                    write_unique(f10, fact10, seen["count"])
                    # If the determiner has the characteristic uncountable, it gets added to this file with the predicate "uncountable" and the determiner as the argument. 

                if definit == "+definite":
                    fact11 = (
                        f"definiteness({lexical_item}). \n"
                    )
                    write_unique(f11, fact11, seen["def"])
                    # If the determiner has the characteristic +definite, it gets added to this file with the predicate "definiteness" and the determiner as the argument. 

                fact13 = (
                    f"{sent}\n"
                )
                write_unique(f13, fact13, seen["sent"])
                # This file includes example sentences for the syntatic category. 

                fact15 = (
                    f"category({lexical_item},'{cate}').\n"
                )
                write_unique(f15, fact15, seen["cate"])
                # It creates a prolog fact that identifies the category of the word.
                # This fact has the new predicate "category", along with the word inside and the category it corresponds to. 
                

    # Complementizer
    elif sheet_name == "Complementizer":
        # This is the path for the output file that will eventually become the prolog file containing the information from the lexicon.
        comp_folder = Path("outputs") / "Complementizer"

        # These are the file names.
        with open(comp_folder / "comp.prolog", "w", encoding= "utf-8") as f, \
            open(comp_folder / "c_selection.prolog", "w", encoding= "utf-8") as f2, \
            open(comp_folder / "case.prolog", "w", encoding= "utf-8") as f3, \
            open(comp_folder / "sentence.txt", "w", encoding= "utf-8") as f4, \
            open(comp_folder / "corpus_tag.prolog", "w", encoding= "utf-8") as f5, \
            open(comp_folder / "category.prolog", "w", encoding= "utf-8") as f6:


            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item'].lower()
                c = row['C-Selection']
                c = c.strip('[]')
                case = row['Case (for prepositional complementizers)'].lower()
                case = case.strip('[]')
                sent = row['Example sentence (optional)']
                cate = row['Category']
                corpus = row['Corpus Tag']
                fact = (
                    f"comp({lexical_item}).\n"
                )
                f.write(fact)
                # It creates the prolog fact that has the predicate 'comp' along with the complementizer as the argument. 

                fact2 = (
                    f"c_selection({lexical_item},{c}).\n"
                )
                f2.write(fact2)
                # These codes create prolog facts for the c-selection column of the excel file titled "Lexicon". 
                # These fact includes the predicate "c_selection", along with the adjective and the C-Selection category the adjective belongs to. 

                fact3 = (
                    f"caseR({lexical_item},{case}).\n"
                )
                f3.write(fact3)
                # These codes create prolog facts for the corpus "Case" of the excel file titled "Lexicon". 
                # These facts includes the predicate "caseR", along with the complentizer and the case category the word belongs to. 
                
                fact4 = (
                    f"{sent}.\n"
                )
                f4.write(fact4)
                # This file includes example sentences for the syntatic category. 

                fact5 = (
                    f"corpus_tag({lexical_item},'{corpus}').\n"
                )
                f5.write(fact5)
                # These codes create prolog facts for the corpus column of the excel file titled "Lexicon". 
                # These facts includes the predicate "corpus_tag", along with the complementizer and the corpus category the complementizer belongs to as the argument. 
                
                fact6 = (
                    f"category({lexical_item},'{cate}').\n"
                )
                f6.write(fact6)
                # It creates a prolog fact that identifies the category of the word.
                # This fact has the predicate "category", along with the word inside and the category it corresponds to as the argument. 
                


    # Modals
    elif sheet_name == "Modals":
        # This is the path for the output file that will eventually become the prolog file containing the information from the lexicon.
        mod_folder = Path("outputs") / "Modals"

        # These are the file names.
        with open(mod_folder/ "mod.prolog","w", encoding= "utf-8") as f:
            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item'].lower()
                fact = (
                    f"vR('{lexical_item}',v:v+_:modal:word('{lexical_item}'),zero).\n"
                )
                f.write(fact)
                # This creates the prolog fact for modal verbs, stating that the verb is modal, then it has the verb, along with the word "zero" as an argument.


    # Auxiliars
    elif sheet_name == "Auxiliars":
        # These are the paths for the output files that will eventually become prolog files containing the information from the lexicon.
        aux_folder = Path("outputs") / "Auxiliars"
        seen = {
        "aux": set(),
        "asp": set(),
        "add": set(),
        "cate": set(),
        "sentences": set()
        }

        # These are the file names.
        with open(aux_folder / "aux.prolog", "w", encoding= "utf-8") as f, \
            open(aux_folder / "aspect.prolog", "w", encoding= "utf-8") as f2, \
            open(aux_folder / "additional_information.prolog", "w", encoding= "utf-8") as f3, \
            open(aux_folder / "category.prolog", "w", encoding= "utf-8") as f4, \
            open(aux_folder / "sentences.txt", "w", encoding= "utf-8") as f5:

            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item']
                aspect = row['Aspect (from TAM)']
                for asp in aspect.split("/"):
                    asp = asp.strip()
                    fact2 = (
                        f"aspect({lexical_item},'{asp}').\n"
                    )
                    write_unique(f2, fact2, seen["asp"]) 
                    # It creates the prolog fact that has the predicate "aspect" along with the auxiliary and the aspect category the word belongs to as the argument.

                add = row['Additinional Info']
                for ad in add.split("/"):
                    ad = ad.strip('[]')
                    fact3 = (
                        f"additional_information({lexical_item},{ad}).\n"
                    )
                    write_unique(f3, fact3, seen["add"])  
                    # There was some information in the Lexicon excel file that did not belong to any category, therefore, I created a prolog fact for it. 
                    #This fact has a predicate with the "additional_information", along with the auxilirary and the information as an argument. 

                cate = row['Category']
                sent = row['Example sentence (optional)']

                fact = (
                    f"aux({lexical_item}).\n"
                )
                write_unique(f, fact, seen["aux"])
                # It creates the prolog fact that has the predicate "aux" along with the auxiliary as the argument. 

                fact4 = (
                    f"category({lexical_item},'{cate}').\n"
                )
                write_unique(f4, fact4, seen["cate"])
                # It creates a prolog fact that identifies the category of the word.
                # This fact has the new predicate "category", along with the word inside and the category it corresponds to as an argument. 
                                
                fact5 = (
                    f"{sent}\n"
                )
                write_unique(f5, fact5, seen["sentences"])
                # This file includes example sentences for the syntatic category. 


    # Pronouns 
    elif sheet_name == "Pronouns":
        # This is the path for the output file that will eventually become the prolog file containing the information from the lexicon.
        per_folder = Path("outputs") / "Pronouns"
        # These are the file names.
        with open(per_folder/ "θR.prolog", "w", encoding= "utf-8") as f1,\
            open(per_folder/ "per.prolog", "w", encoding= "utf-8") as f2, \
            open(per_folder/ "caseR.prolog", "w", encoding= "utf-8") as f3, \
            open(per_folder/ "possesive.prolog", "w", encoding= "utf-8") as f5, \
            open(per_folder/ "personal.prolog", "w", encoding= "utf-8") as f6, \
            open(per_folder/ "demostrative.prolog", "w", encoding= "utf-8") as f7, \
            open(per_folder/ "quantification.prolog", "w", encoding= "utf-8") as f8, \
            open(per_folder/ "interrogative.prolog", "w", encoding= "utf-8") as f9, \
            open(per_folder/ "definiteness.prolog", "w", encoding= "utf-8") as f10, \
            open(per_folder/ "polarity.prolog", "w", encoding= "utf-8") as f11, \
            open(per_folder/ "subcategory.prolog", "w", encoding= "utf-8") as f12, \
            open(per_folder/ "sentence.txt", "w", encoding= "utf-8") as f13, \
            open(per_folder/ "category.prolog", "w", encoding= "utf-8") as f14:

            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item']
                phi = list(row['Phi Features'])
                poss = row['Possesive'].lower()
                per = row['Personal'].lower()
                dem = row['Demonstrative'].lower()
                quan = row['Quantification'].lower()
                int = row['Interrogative'].lower()
                definit = row['Definiteness'].lower()
                polar = row['Polarity'].lower()
                sent = row['Example sentence (optional)']
                cate = row['Category']
                gen = row['Gender']

                sub_cat = row['Subcategory']
                sub_cat = sub_cat.strip("[]")
                for sub in sub_cat.split(","):
                    sub = sub.strip()
                    fact12 =(
                    f"subcategory('{lexical_item}','{sub}').\n"
                    )
                    f12.write(fact12)
                # These codes create prolog facts for the "Subcategory" column of the excel file titled "Lexicon". 
                # These facts includes the predicate "subclass", along with the word and the subclass category the pronoun belongs to as the arguments. 
                                        
                cases = row['Case']
                cases = cases.strip("[]")
                for case in cases.split(","):
                    case = case.strip()
                    fact3 = (
                    f"caseR('{lexical_item}',{case}).\n"
                    )
                    f3.write(fact3)
                # These codes create prolog facts for the corpus "Case" of the excel file titled "Lexicon". 
                # These facts includes the predicate "caseR", along with the word and the case category the word belongs to as the arguments. 

                fact1 = (
                    f"θR('{lexical_item}').\n"
                )
                f1.write(fact1)
                # It creates the prolog fact that has the predicate "ΘR" along with the pronoun as the argument. 

                if gen == "_":
                    fact4 =(
                        f"per('{lexical_item}',{phi}).\n"                         
                    )
                    f2.write(fact4)
                
                else: 
                    fact4 = (
                        f"per('{lexical_item}',{phi}). %{gen} \n"
                    )
                    f2.write(fact4)
                # It creates the prolog fact that has the predicate "per" along with the pronoun and the phi features as the argument. 
                # If the pronoun has a gramatical gender, it has been added to the fact as a comment.                
                
                if poss == "possesive":
                    fact5 =(
                        f"possesive('{lexical_item}').\n"
                    )
                    f5.write(fact5)
                # If the pronoun has the characteristic possesive, it gets added to this file with the predicate "possesive" and the pronoun as the argument. 

                if per == "personal":
                    fact6 =(
                        f"personal('{lexical_item}').\n"
                    )
                    f6.write(fact6)
                # If the pronoun has the characteristic personal, it gets added to this file with the predicate "personal" and the pronoun as the argument. 

                if dem == "demonstrative":
                    fact7 =(
                        f"demonstrative('{lexical_item}').\n"
                    )
                    f7.write(fact7)
                # If the pronoun has the characteristic demonstrative, it gets added to this file with the predicate "demonstrative" and the pronoun as the argument. 

                if quan == "quantificational":
                    fact8 =(
                        f"quantificational('{lexical_item}').\n"
                    )
                    f8.write(fact8)
                # If the pronoun has the characteristic quantificational, it gets added to this file with the predicate "quantificational" and the pronoun as the argument. 

                if int == "interrogative":
                    fact9 =(
                        f"interrogative('{lexical_item}').\n"
                    )
                    f9.write(fact9)
                # It creates the prolog fact that has the predicate "interrogative" along with the pronoun as the argument. 

                if definit == "definite":
                    fact10 =(
                        f"definite('{lexical_item}').\n"
                    )
                    f10.write(fact10)
                # It creates the prolog fact that has the predicate "definite" along with the pronoun as the argument. 

                if polar == "positive":
                    fact11 =(
                        f"positive('{lexical_item}').\n"
                    )
                    f11.write(fact11)
                # If the pronoun has the characteristic positive, it gets added to this file with the predicate "positive" and the pronoun as the argument. 

                
                if polar == "negative":
                    fact11 =(
                        f"negative('{lexical_item}').\n"
                    )
                    f11.write(fact11)
                    # If the pronoun has the characteristic negative, it gets added to this file with the predicate "negative" and the pronoun as the argument. 

                fact13 = (
                    f"{sent}\n"
                )
                f13.write(fact13)
                # This file includes example sentences for the syntatic category. 

                fact14 = (
                    f"category({lexical_item},'{cate}').\n"
                )
                f14.write(fact14)
                # It creates a prolog fact that identifies the category of the word.
                # This fact has the new predicate "category", along with the word inside and the category it corresponds to. 
                                



# Tenses
    elif sheet_name == "Tenses":
        # This is the path for the output file that will eventually become the prolog file containing the information from the lexicon.
        tense_folder = Path("outputs") / "Tense"
        # These are the file names.
        with open(tense_folder / "tenses.prolog", "w", encoding= "utf-8") as f, \
            open(tense_folder / "caseR.prolog",  "w", encoding= "utf-8") as f2, \
            open(tense_folder / "mood.prolog",  "w", encoding= "utf-8") as f3, \
            open(tense_folder / "epp_features.prolog",  "w", encoding= "utf-8") as f4, \
            open(tense_folder / "category.prolog",  "w", encoding= "utf-8") as f5, \
            open(tense_folder / "corpus_tag.prolog",  "w", encoding= "utf-8") as f6:
            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item'].lower()
                tense = row['tense']
                case = row['Case'].lower()
                mood = row['mood'].lower()
                epp = row['EPP feature'].lower()
                corpus = row['Corpus Tag']
                cat = row['Category']
                fact = (
                    f"tense('{lexical_item}',{tense}).\n"
                )
                f.write(fact)
                # It creates the prolog fact that has the predicate "tense" along with the word and the tense category the word belongs to as the argument.

                fact2 = (
                    f"caseR('{lexical_item}',{case}).\n"
                )
                f2.write(fact2)
                # These codes create prolog facts for the corpus "Case" of the excel file titled "Lexicon". 
                # These facts includes the predicate "caseR", along with the word and the case category the word belongs to. 
                
                fact3 = (
                    f"mood('{lexical_item}',{mood}).\n"
                )
                f3.write(fact3)
                # These codes create prolog facts for the corpus "Mood" of the excel file titled "Lexicon". 
                # These facts includes the predicate "mood", along with the word and the mood category the word belongs to. 
                                
                if epp == "yes":
                    fact4 = (
                        f"epp_features('{lexical_item}').\n"
                    )
                    f4.write(fact4)
                # If the word has the EPP characteristic, it gets added to this file with the predicate "epp_features" and the word as the argument. 

                fact5 = (
                    f"category('{lexical_item}','{cat}').\n"
                )
                f5.write(fact5)
                # It creates a prolog fact that identifies the category of the word.
                # This fact has the new predicate "category", along with the word inside and the category it corresponds to. 

                fact6 = (
                    f"corpus_tag('{lexical_item}','{corpus}').\n"
                )
                f6.write(fact6)
                # These codes create prolog facts for the corpus column of the excel file titled "Lexicon". 
                # These facts includes the predicate "corpus_tag", along with the word and the corpus category the word belongs to. 
                                
    
# Wh
    elif sheet_name == "Wh":
        # These are the paths for the output files that will eventually become prolog files containing the information from the lexicon.
        wh_folder = Path("outputs") / "Wh"
        seen = {
        "wh": set(),
        "whR": set(),
        "cate": set(),
        "sub": set()
        }

        # These are the file names.
        with open(wh_folder / "wh.prolog","w", encoding= "utf-8") as f1,\
            open(wh_folder / "whR.prolog", "w", encoding= "utf-8") as f2, \
            open(wh_folder / "category.prolog", "w", encoding= "utf-8") as f3, \
            open(wh_folder / "subcategory.prolog", "w", encoding= "utf-8") as f4:
            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item']
                cate = row['Category']
                sub = row['Subcategory']
                fact1 = (
                    f"θR({lexical_item}).\n"
                )
                write_unique(f1, fact1, seen["wh"])
                # It creates the prolog fact that has the predicate "ΘR" along with the word as the argument. 

                fact2 = (
                    f"whR({lexical_item}).\n"
                )
                write_unique(f2, fact2, seen["whR"])
                # It creates the prolog fact that has the predicate "whR" along with the word as the argument. 

                fact3 = (
                    f"category({lexical_item},'{cate}'). \n"
                )
                write_unique(f3, fact3, seen["cate"])
                # It creates a prolog fact that identifies the category of the word.
                # This fact has the predicate "category", along with the word inside and the category it corresponds to. 
                                
                fact4 = (
                    f"subcategory({lexical_item},'{sub}'). \n"
                )
                write_unique(f4, fact4, seen["sub"])
                # These codes create prolog facts for the "Subcategory" column of the excel file titled "Lexicon". 
                # These facts includes the predicate "subclass", along with the word and the subclass category the word belongs to as the arguments. 
                
    
# Irregulars
    elif sheet_name == "Irregular":
        # These are the paths for the output files that will eventually become prolog files containing the information from the lexicon.
        ireg_folder = Path("outputs") / "Irregulars"
        seen = {
        "irreg1": set(),
        "irreg2": set(),
        "irreg3": set(),
        "irreg4": set(),
        }
        
        # These are the file names.
        with open(ireg_folder / "irregularV.prolog", "w", encoding= "utf-8") as f1,\
            open(ireg_folder / "irregularV2.prolog", "w", encoding= "utf-8") as f2, \
            open(ireg_folder / "irregularV3.prolog", "w", encoding= "utf-8") as f3, \
            open(ireg_folder / "irregularVspell.prolog", "w", encoding= "utf-8") as f4:
            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item'].lower()
                verb = row['Verb'].lower()
                end = row['Ending']
                end = end.replace("'", "''")
                tense = row['Tense']
                num = row['Number']
                fact1 = (
                    f"irregularV({lexical_item},{verb},{end}). \n"
                )
                write_unique(f1, fact1, seen["irreg1"])
                # This prolog fact contains the irregular verb, the root verb and the verb ending. 

                fact2 = (
                    f"irregularV(_Phil,{tense},{lexical_item},{verb}). \n"
                )
                write_unique(f2, fact2, seen["irreg2"])
                # This prolog fact contains the irregular verb, the tense, the root verb. 

                fact3 = (
                    f"irregularV('{num}',{tense},{lexical_item},{verb}). \n"
                )
                write_unique(f3, fact3, seen["irreg3"])
                # This prolog fact contains the number, the tense, the irregular verb, along with the root verb. 

                fact4 = (
                    f"irregularVspell({end},{lexical_item},{verb}). \n"
                )
                write_unique(f4, fact4, seen["irreg4"])
                # This prolog fact contains the verb ending, irregular verb and the root verb. 

    # Conectors (Coordinators)
    elif sheet_name == "Conectors (Coordinators)":
        # This is the path for the output file that will eventually become the prolog file containing the information from the lexicon.
        conj_folder = Path("outputs") / "Conectors"

        # These are the file names.
        with open(conj_folder / "conj.prolog", "w", encoding= "utf-8") as f, \
            open(conj_folder / "corpus_tag.prolog", "w", encoding= "utf-8") as f2, \
            open(conj_folder / "category.prolog", "w", encoding= "utf-8") as f3, \
            open(conj_folder / "c_selection.prolog", "w", encoding= "utf-8") as f4, \
            open(conj_folder / "sentence.txt", "w", encoding= "utf-8") as f5:
            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item'].lower()
                corpus = row['Corpus Tag']
                cate = row['Category']
                c = row['C-Selection']
                sent = row['Example sentence (optional)']
                fact = (
                    f"conj('{lexical_item}').\n"
                )
                f.write(fact)
                # It creates the prolog fact that has the predicate "conj" along with the coordinator as the argument. 

                fact2  = (
                    f"corpus_tag('{lexical_item}','{corpus}').\n"
                )
                f2.write(fact2)
                # These codes create prolog facts for the corpus column of the excel file titled "Lexicon". 
                # These facts includes the predicate "corpus_tag", along with the word and the corpus category the word belongs to as the arguments. 
                

                fact3 = (
                    f"category('{lexical_item}','{cate}').\n"
                )
                f3.write(fact3)
                # It creates a prolog fact that identifies the category of the word.
                # This fact has the new predicate "category", along with the coordinator as the argument and the category it corresponds to as the arguments. 

                fact4 = (
                    f"c_selection('{lexical_item}','{c}').\n"
                )
                f4.write(fact4)
                # These codes create prolog facts for the c-selection column of the excel file titled "Lexicon". 
                # These facts includes the predicate "c_selection", along with the coordinator and the C-Selection category the coordinator belongs to as the arguments. 
                
                fact5 = (
                    f"{sent}\n"
                )
                f5.write(fact5)
                # This file includes example sentences for the syntatic category. 

    # Neg
    elif sheet_name == "Neg":
        # This is the path for the output file that will eventually become the prolog file containing the information from the lexicon.
        neg_folder = Path("outputs") / "Neg"

        # These are the file names.
        with open(neg_folder / "neg.prolog", "w", encoding= "utf-8") as f, \
            open(neg_folder / "polarity.prolog", "w", encoding= "utf-8") as f2, \
            open(neg_folder / "frequency.prolog", "w", encoding= "utf-8") as f3, \
            open(neg_folder/ "category.prolog", "w", encoding= "utf-8") as f4:

            for _, row in df.iterrows():
                lexical_item = atom(row['Lexical_Item'].lower())
                cat = row['Category']
                polar = atom(row['Polarity'])
                fact = (
                    f"neg({lexical_item}).\n"
                )
                f.write(fact)
                # It creates the prolog fact that has the predicate 'neg' along with the word as the argument. 

                fact2 = (
                    f"polarity({lexical_item},{polar}).\n"
                )
                f2.write(fact2)
                # It creates the prolog fact that has the predicate 'polarity' along with the word and the degree of polarity as the argument. 

                fact3 = (
                    f"frequency({lexical_item}).\n"
                )
                f3.write(fact3)
                # It creates the prolog fact that has the predicate 'frequency' along with the word as the argument. 

                fact4 = (
                    f"category({lexical_item},'{cat}').\n"
                )
                f4.write(fact4)
                # It creates a prolog fact that identifies the category of the word.
                # This fact has the predicate "category", along with the word inside and the category it corresponds to as the arguments. 

    # Quantifiers
    elif sheet_name == "Quantifiers":
        # This is the path for the output file that will eventually become the prolog file containing the information from the lexicon.
        quan_folder = Path("outputs") / "Quantifiers"

        # These are the file names.
        with open(quan_folder / "q.prolog","w", encoding= "utf-8") as f:
            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item'].lower()
                fact = (
                    f"q({lexical_item}).\n"
                )
                f.write(fact)
                # It creates the prolog fact that has the predicate 'q' along with the word as the argument. 


    # Intensifiers
    elif sheet_name == "Intensifiers":
        # This is the path for the output file that will eventually become the prolog file containing the information from the lexicon.
        int_folder = Path("outputs") / "Intensifiers"

        # These are the file names.
        with open(int_folder / "int.prolog","w", encoding= "utf-8") as f:
            for _, row in df.iterrows():
                lexical_item = row['Lexical_Item'].lower()
                fact = (
                    f"int({lexical_item}).\n"
                )
                f.write(fact)
                # It creates the prolog fact that has the predicate 'int' along with the word as the argument. 

    # Degree
    elif sheet_name == "Degree - MOVER":
        # This is the path for the output file that will eventually become the prolog file containing the information from the lexicon.
        deg_folder = Path("outputs") / "Degree"

        # These are the file names.
        with open(deg_folder / "deg.prolog", "w", encoding= "utf-8") as f, \
            open(deg_folder / "corpus_tag.prolog", "w", encoding= "utf-8") as f2, \
            open(deg_folder / "category.prolog", "w", encoding= "utf-8") as f3, \
            open(deg_folder / "c_selection.prolog", "w", encoding= "utf-8") as f4:
            
            for _, row in df.iterrows():
                lexical_item = atom(row['Lexical_Item'].lower())
                corpus = row['Corpus Tag']
                cat = row['Category']
                c_select = row['C-Selection']
                for c in c_select.split("/"):
                    c = c.strip()
                    fact4 = (
                    f"c_selection({lexical_item},'{c}').\n"
                    )
                    f4.write(fact4)
                    # It creates the prolog fact that has the predicate "c_selection" along with the word and the c_selection category the word belongs to as the argument.

                fact = (
                    f"deg({lexical_item}).\n"
                )
                f.write(fact)
                # It creates the prolog fact that has the predicate "deg" along with the word as the argument.

                fact2 = (
                    f"corpus_tag({lexical_item},'{corpus}').\n"
                )
                f2.write(fact2)
                # These codes create prolog facts for the corpus column of the excel file titled "Lexicon". 
                # These facts includes the predicate "corpus_tag", along with the word and the corpus category the word belongs to. 

                fact3 = (
                    f"category({lexical_item},'{cat}').\n"
                )
                f3.write(fact3)
                # It creates a prolog fact that identifies the category of the word.
                # This fact has the predicate "category", along with the word inside and the category it corresponds to. 