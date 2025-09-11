#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MODULE PRINCIPAL: Injection de Mise en Forme Conditionnelle
Utilise xlwings + VBA pour ré-injecter les règles après génération openpyxl
"""

import os
import json
import xlwings as xw
from typing import Dict, List, Any, Optional
import tempfile
import shutil

class ConditionalFormattingInjector:
    """
    Classe principale pour injecter la mise en forme conditionnelle dans les fichiers Excel
    générés par openpyxl, en utilisant xlwings + VBA
    """
    
    def __init__(self, rules_json_path: str):
        """
        Initialiser avec le fichier JSON des règles
        
        Args:
            rules_json_path: Chemin vers le JSON exporté (conditional_formatting_export_fixed.json)
        """
        self.rules_json_path = rules_json_path
        self.rules = self._load_rules()
        
    def _load_rules(self) -> Dict[str, List[Dict]]:
        """Charger les règles depuis le JSON et les organiser par feuille"""
        try:
            with open(self.rules_json_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            
            # Réorganiser les données : {sheet_name: [rules]}
            organized_rules = {}
            for sheet in data.get('sheets', []):
                sheet_name = sheet.get('name', '')
                rules = sheet.get('rules', [])
                if sheet_name and rules:
                    organized_rules[sheet_name] = rules
            
            print(f"📊 Règles chargées pour {len(organized_rules)} feuilles")
            return organized_rules
            
        except Exception as e:
            print(f"❌ Erreur lors du chargement des règles: {e}")
            return {}
    
    def inject_formatting(self, excel_file_path: str, backup: bool = True) -> bool:
        """
        Injecter la mise en forme conditionnelle dans un fichier Excel existant
        
        Args:
            excel_file_path: Chemin vers le fichier Excel à traiter
            backup: Créer une sauvegarde avant modification
            
        Returns:
            True si succès, False sinon
        """
        
        if not os.path.exists(excel_file_path):
            print(f"❌ Fichier non trouvé: {excel_file_path}")
            return False
            
        if not self.rules:
            print("❌ Aucune règle chargée")
            return False
        
        # Créer une sauvegarde si demandé
        if backup:
            backup_path = f"{excel_file_path}.backup"
            try:
                shutil.copy2(excel_file_path, backup_path)
                print(f"💾 Sauvegarde créée: {backup_path}")
            except Exception as e:
                print(f"⚠️ Impossible de créer la sauvegarde: {e}")
        
        try:
            # Ouvrir le fichier avec xlwings
            print(f"📖 Ouverture de {excel_file_path}")
            app = xw.App(visible=False, add_book=False)
            wb = app.books.open(os.path.abspath(excel_file_path))
            
            # Traiter chaque feuille
            success_count = 0
            total_rules = 0
            
            for sheet_name, sheet_rules in self.rules.items():
                if sheet_name in [sheet.name for sheet in wb.sheets]:
                    print(f"🔧 Traitement de la feuille: {sheet_name}")
                    ws = wb.sheets[sheet_name]
                    
                    # Générer et exécuter le code VBA pour cette feuille
                    vba_code = self._generate_vba_for_sheet(sheet_name, sheet_rules)
                    if vba_code:
                        try:
                            print(f"   ⚙️ Exécution VBA pour {len(sheet_rules)} règles...")
                            
                            # Créer une macro temporaire et l'exécuter
                            macro_name = f"ApplyFormattingTo{sheet_name.replace(' ', '').replace('>', '').replace('<', '')}"
                            wb.macro(vba_code)(macro_name)
                            success_count += 1
                            total_rules += len(sheet_rules)
                        except Exception as e:
                            print(f"   ❌ Erreur VBA pour {sheet_name}: {e}")
                else:
                    print(f"⚠️ Feuille non trouvée: {sheet_name}")
            
            # Sauvegarder
            wb.save()
            wb.close()
            app.quit()
            
            print(f"✅ Injection terminée: {success_count} feuilles, {total_rules} règles")
            return success_count > 0
            
        except Exception as e:
            print(f"❌ Erreur lors de l'injection: {e}")
            return False
    
    def _generate_vba_for_sheet(self, sheet_name: str, rules: List[Dict]) -> str:
        """
        Générer le code VBA pour appliquer les règles à une feuille
        
        Args:
            sheet_name: Nom de la feuille
            rules: Liste des règles pour cette feuille
            
        Returns:
            Code VBA à exécuter
        """
        
        if not rules:
            return ""
        
        vba_lines = [
            f"Sub ApplyFormattingTo{sheet_name.replace(' ', '')}()",
            f"    Dim ws As Worksheet",
            f"    Set ws = ThisWorkbook.Sheets(\"{sheet_name}\")",
            f"    Dim rng As Range",
            f"    Dim condition As Object",
            f"",
        ]
        
        for i, rule in enumerate(rules):
            vba_rule = self._convert_rule_to_vba(rule, i)
            if vba_rule:
                vba_lines.extend(vba_rule)
                vba_lines.append("")
        
        vba_lines.extend([
            "End Sub",
            "",
            f"Call ApplyFormattingTo{sheet_name.replace(' ', '')}"
        ])
        
        return "\n".join(vba_lines)
    
    def _convert_rule_to_vba(self, rule: Dict, index: int) -> List[str]:
        """
        Convertir une règle JSON en code VBA
        
        Args:
            rule: Dictionnaire de la règle
            index: Index de la règle (pour nommage unique)
            
        Returns:
            Liste de lignes VBA
        """
        
        rule_type = rule.get('type', '')
        applies_to = rule.get('appliesTo', [])
        
        if not applies_to:
            return []
        
        vba_lines = []
        
        # Traiter chaque zone d'application
        for i, address_with_sheet in enumerate(applies_to):
            # Extraire l'adresse (supprimer le nom de la feuille si présent)
            if '!' in address_with_sheet:
                sheet_name, address = address_with_sheet.split('!', 1)
            else:
                address = address_with_sheet
            
            # Nettoyer l'adresse
            address = address.replace('$', '')
            
            vba_lines.extend([
                f"    ' Règle {index + 1}-{i + 1}: {rule_type} sur {address}",
                f"    Set rng = ws.Range(\"{address}\")",
                f"    rng.FormatConditions.Delete",
            ])
            
            if rule_type == 'DataBar':
                vba_lines.extend(self._generate_databar_vba(rule))
            elif rule_type == 'CellValue':
                vba_lines.extend(self._generate_cellvalue_vba(rule))
            elif rule_type == 'Expression':
                vba_lines.extend(self._generate_expression_vba(rule))
            else:
                vba_lines.append(f"    ' Type non supporté: {rule_type}")
            
            vba_lines.append("")
        
        return vba_lines
    
    def _generate_databar_vba(self, rule: Dict) -> List[str]:
        """Générer VBA pour une DataBar"""
        return [
            "    Dim dataBar As Object",
            "    Set dataBar = rng.FormatConditions.AddDatabar()",
            "    ' Configuration DataBar par défaut",
        ]
    
    def _generate_cellvalue_vba(self, rule: Dict) -> List[str]:
        """Générer VBA pour une règle CellValue"""
        # Récupérer les paramètres
        operator = rule.get('operator', 'Equal')
        formula1 = rule.get('formula1', '')
        formula2 = rule.get('formula2', '')
        
        # Convertir l'opérateur
        xl_operator = self._convert_operator_cellvalue(operator)
        
        if formula2:
            vba_lines = [
                f"    Set condition = rng.FormatConditions.Add(xlCellValue, {xl_operator}, \"{formula1}\", \"{formula2}\")",
            ]
        else:
            vba_lines = [
                f"    Set condition = rng.FormatConditions.Add(xlCellValue, {xl_operator}, \"{formula1}\")",
            ]
        
        # Ajouter la mise en forme par défaut pour CellValue
        vba_lines.extend([
            "    condition.Interior.Color = RGB(255, 199, 206)",  # Rouge clair
            "    condition.Font.Color = RGB(156, 0, 6)",          # Rouge foncé
        ])
        
        return vba_lines
    
    def _generate_expression_vba(self, rule: Dict) -> List[str]:
        """Générer VBA pour une règle expression"""
        formula1 = rule.get('formula1', '')
        
        vba_lines = [
            f"    Set condition = rng.FormatConditions.Add(xlExpression, , \"{formula1}\")",
        ]
        
        # Ajouter la mise en forme par défaut pour Expression
        vba_lines.extend([
            "    condition.Interior.Color = RGB(198, 239, 206)",  # Vert clair
            "    condition.Font.Color = RGB(0, 97, 0)",          # Vert foncé
        ])
        
        return vba_lines
    
    def _generate_formatting_vba(self, dxf: Dict) -> List[str]:
        """Générer VBA pour la mise en forme (couleurs, police, etc.)"""
        vba_lines = []
        
        # Couleur de fond
        if 'fill' in dxf and 'bgColor' in dxf['fill']:
            bg_color = dxf['fill']['bgColor'].get('rgb', '')
            if bg_color:
                # Convertir RGB hex to VBA
                vba_lines.append(f"    condition.Interior.Color = &H{bg_color[2:]}")
        
        # Couleur de police
        if 'font' in dxf and 'color' in dxf['font']:
            font_color = dxf['font']['color'].get('rgb', '')
            if font_color:
                vba_lines.append(f"    condition.Font.Color = &H{font_color[2:]}")
        
        # Police en gras
        if 'font' in dxf and dxf['font'].get('b'):
            vba_lines.append("    condition.Font.Bold = True")
        
        return vba_lines
    
    def _convert_operator_cellvalue(self, operator: str) -> str:
        """Convertir l'opérateur JSON en constante Excel VBA pour CellValue"""
        operator_map = {
            'Equal': 'xlEqual',
            'NotEqual': 'xlNotEqual',
            'Greater': 'xlGreater',
            'GreaterEqual': 'xlGreaterEqual',
            'Less': 'xlLess',
            'LessEqual': 'xlLessEqual',
            'Between': 'xlBetween',
            'NotBetween': 'xlNotBetween',
        }
        return operator_map.get(operator, 'xlEqual')

# Fonction utilitaire
def inject_conditional_formatting(excel_file: str, rules_json: str = None) -> bool:
    """
    Fonction simplifiée pour injecter la mise en forme conditionnelle
    
    Args:
        excel_file: Chemin du fichier Excel
        rules_json: Chemin du JSON (par défaut: conditional_formatting_export_fixed.json)
        
    Returns:
        True si succès
    """
    
    if rules_json is None:
        rules_json = "conditional_formatting_export_fixed.json"
    
    if not os.path.exists(rules_json):
        print(f"❌ Fichier de règles non trouvé: {rules_json}")
        return False
    
    injector = ConditionalFormattingInjector(rules_json)
    return injector.inject_formatting(excel_file)

if __name__ == "__main__":
    print("🧪 TEST MODULE INJECTION")
    print("=" * 40)
    
    # Test avec un fichier qui correspond au JSON
    from openpyxl import Workbook
    
    # Créer un fichier test avec les bonnes feuilles
    wb = Workbook()
    
    # Supprimer la feuille par défaut
    wb.remove(wb.active)
    
    # Créer les feuilles correspondant au JSON
    sheets_to_create = ["Questionnaire ESG", "Grille Score", "Check"]
    
    for sheet_name in sheets_to_create:
        ws = wb.create_sheet(title=sheet_name)
        
        # Ajouter quelques données test
        if sheet_name == "Questionnaire ESG":
            ws['D25'] = "Test1"
            ws['F14'] = 10
            ws['F15'] = 20
        elif sheet_name == "Grille Score":
            ws['G170'] = "TestGrille"
            ws['H170'] = "TestH"
        elif sheet_name == "Check":
            ws['F17'] = 0.2
            ws['F18'] = 0.5
    
    test_file = "test_injection_complete.xlsx"
    wb.save(test_file)
    wb.close()
    
    print(f"📁 Fichier test créé: {test_file}")
    print(f"   Feuilles: {sheets_to_create}")
    
    # Tester l'injection
    success = inject_conditional_formatting(test_file)
    
    if success:
        print("✅ Test d'injection réussi!")
        print(f"📄 Vérifier le fichier: {test_file}")
        print("💡 Ouvrir dans Excel pour voir la mise en forme conditionnelle")
    else:
        print("❌ Test d'injection échoué")
    
    # Ne pas nettoyer pour permettre la vérification manuelle
    print(f"🗃️ Fichiers conservés pour vérification:")
    print(f"   - {test_file}")
    print(f"   - {test_file}.backup")
