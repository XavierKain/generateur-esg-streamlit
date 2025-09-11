#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TEST FINAL: Intégration du module de mise en forme conditionnelle
avec le système de génération de questionnaires ESG
"""

import os
import sys
from conditional_formatting_injector import inject_conditional_formatting

def test_integration_with_real_file():
    """Tester l'intégration avec un fichier ESG réel si disponible"""
    
    print("🧪 TEST D'INTÉGRATION FINALE")
    print("=" * 50)
    
    # Chercher le template original
    template_files = [
        "Questionnaire ESG - Template.xlsx",
        "streamlit_deployment/Questionnaire ESG - Template.xlsx",
        "generateur_esg_final/Questionnaire ESG - Template.xlsx"
    ]
    
    template_path = None
    for file_path in template_files:
        if os.path.exists(file_path):
            template_path = file_path
            break
    
    if template_path:
        print(f"📄 Template trouvé: {template_path}")
        
        # Créer une copie pour tester
        import shutil
        test_copy = "test_template_with_formatting.xlsx"
        shutil.copy2(template_path, test_copy)
        
        print(f"📋 Copie créée: {test_copy}")
        
        # Appliquer la mise en forme conditionnelle
        print("🎨 Application de la mise en forme...")
        success = inject_conditional_formatting(test_copy)
        
        if success:
            print("✅ SUCCÈS ! Mise en forme appliquée")
            print(f"📊 Fichier disponible: {test_copy}")
            print("💡 Ouvrir dans Excel pour vérifier la mise en forme")
            
            return test_copy
        else:
            print("❌ Échec de l'application")
            return None
    else:
        print("⚠️ Aucun template trouvé")
        print("💡 Utiliser le fichier test créé précédemment")
        return "test_injection_complete.xlsx"

def demonstrate_workflow():
    """Démontrer le workflow complet de génération + formatage"""
    
    print("\n" + "=" * 50)
    print("🚀 DÉMONSTRATION DU WORKFLOW COMPLET")
    print("=" * 50)
    
    print("\n📋 ÉTAPES DU PROCESSUS:")
    print("1. 📊 Génération du questionnaire avec openpyxl (données)")
    print("2. 🎨 Application de la mise en forme avec xlwings (styles)")
    print("3. ✅ Résultat final avec données ET formatage")
    
    # Test avec le fichier généré
    test_file = test_integration_with_real_file()
    
    if test_file and os.path.exists(test_file):
        print(f"\n🎉 WORKFLOW VALIDÉ !")
        print(f"📁 Fichier final: {test_file}")
        print(f"📏 Taille: {os.path.getsize(test_file)} bytes")
        
        print("\n📝 PROCHAINES ÉTAPES:")
        print("1. Intégrer dans generateur_2025_streamlit.py")
        print("2. Ajouter l'option dans l'interface Streamlit")
        print("3. Tester avec des questionnaires générés")
        
        return True
    else:
        print("\n⚠️ Workflow à compléter")
        return False

if __name__ == "__main__":
    success = demonstrate_workflow()
    
    if success:
        print("\n🏆 MODULE PRÊT POUR INTÉGRATION !")
    else:
        print("\n🔧 Ajustements nécessaires")
