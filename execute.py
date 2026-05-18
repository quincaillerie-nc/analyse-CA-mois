# -*- coding: utf-8 -*-
"""
EXÉCUTION GLOBALE - Toutes les sociétés
========================================
Lance tous les launcher.py et consolide les résultats
"""

import os
import sys
import subprocess
import smtplib
import ssl
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import datetime
from pathlib import Path
import importlib.util
import openpyxl
from openpyxl.styles import Font
import shutil

# ==========================================
# CONFIGURATION
# ==========================================

DOSSIER_RACINE = Path(__file__).parent
DOSSIER_ARCHIVES = DOSSIER_RACINE / "archives"

DESTINATAIRES = [
    'support@quincaillerie.nc',
    'n.leroux@quincaillerie.nc'
]


# Configuration SMTP
SMTP_CONFIG = {
    'SMTP_HOST': 'smtp.hostinger.com',
    'SMTP_PORT': 465,
    'SMTP_EMAIL': 'support@robot-nc.com',
    'SMTP_PASSWORD': 'Stoyann_19031985',
    'FROM_NAME': 'Analyses Commercial',
    'FROM_EMAIL': 'support@robot-nc.com'
}

# Liste des dossiers d'analyse
DOSSIERS_ANALYSE = [
    'analyse_ca_sqlite_avb',
    'analyse_ca_sqlite_aw',
    'analyse_ca_sqlite_bb',
    'analyse_ca_sqlite_dq',
    'analyse_ca_sqlite_fmb',
    'analyse_ca_sqlite_hd',
    'analyse_ca_sqlite_kone',
    'analyse_ca_sqlite_koumac',
    'analyse_ca_sqlite_ld',
    'analyse_ca_sqlite_meare',
    'analyse_ca_sqlite_paita',
    'analyse_ca_sqlite_qc',
    'analyse_ca_sqlite_sitec',
    'analyse_ca_sqlite_vkp',
]


def creer_dossier_archive():
    """Crée un sous-dossier d'archive avec timestamp."""
    timestamp = datetime.now().strftime('%d-%m_%H-%M')
    dossier_exec = DOSSIER_ARCHIVES / timestamp
    dossier_exec.mkdir(parents=True, exist_ok=True)
    return dossier_exec


def extraire_trigramme(nom_dossier):
    """Extrait le trigramme du nom du dossier."""
    parties = nom_dossier.split('_')
    if len(parties) >= 4:
        return parties[-1]
    return nom_dossier


def charger_config(dossier):
    """Charge le fichier config.py d'un dossier."""
    config_path = dossier / 'config.py'
    if not config_path.exists():
        return None
    
    try:
        spec = importlib.util.spec_from_file_location("config", config_path)
        config = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(config)
        return config
    except:
        return None


def executer_launcher(dossier):
    """Exécute le launcher.py d'un dossier en SILENCE TOTAL."""
    launcher_path = dossier / 'launcher.py'
    
    if not launcher_path.exists():
        return {'succes': False, 'code_retour': -1, 'duree': 0}
    
    debut = datetime.now()
    
    try:
        result = subprocess.run(
            [sys.executable, str(launcher_path)],
            cwd=str(dossier),
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=600
        )
        
        duree = (datetime.now() - debut).total_seconds()
        return {'succes': result.returncode == 0, 'code_retour': result.returncode, 'duree': duree}
        
    except subprocess.TimeoutExpired:
        return {'succes': False, 'code_retour': -2, 'duree': 600}
    except Exception:
        return {'succes': False, 'code_retour': -3, 'duree': (datetime.now() - debut).total_seconds()}


def collecter_et_archiver_fichiers(dossier, trigramme, dossier_archive):
    """Collecte les fichiers Excel et les copie dans le dossier d'archive."""
    fichiers_archives = []
    pattern = f"analyse_ca_{trigramme}_*.xlsx"
    
    # Chercher dans le dossier de la société
    for fichier in dossier.glob(pattern):
        # Copier vers le dossier d'archive
        fichier_archive = dossier_archive / fichier.name
        shutil.copy2(fichier, fichier_archive)
        fichiers_archives.append(fichier_archive)
    
    return fichiers_archives


def creer_rapport_config(resultats, dossier_archive):
    """Crée un fichier Excel avec la config de chaque société."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    
    for trigramme, info in sorted(resultats.items()):
        if not info['config']:
            continue
        
        ws = wb.create_sheet(trigramme.upper())
        config = info['config']
        
        ws['A1'] = f'CONFIGURATION - {trigramme.upper()}'
        ws['A1'].font = Font(bold=True, size=14)
        ws.merge_cells('A1:B1')
        
        row = 3
        ws[f'A{row}'] = 'NOM ENTREPRISE'
        ws[f'B{row}'] = getattr(config, 'NOM_ENTREPRISE', 'N/A')
        row += 1
        
        ws[f'A{row}'] = 'SEUIL TIERS INTERNE'
        ws[f'B{row}'] = getattr(config, 'SEUIL_TIERS_INTERNE', 'N/A')
        row += 2
        
        ws[f'A{row}'] = 'TIERS INTERNES AUTORISÉS'
        ws[f'A{row}'].font = Font(bold=True)
        row += 1
        
        for t in getattr(config, 'TIERS_INTERNES_AUTORISES', []):
            ws[f'A{row}'] = t
            row += 1
        
        ws.column_dimensions['A'].width = 30
        ws.column_dimensions['B'].width = 50
    
    fichier_config = dossier_archive / 'CONFIGURATION.xlsx'
    wb.save(fichier_config)
    return fichier_config


def creer_rapport_html(resultats, dossier_archive):
    """Crée un rapport HTML de l'exécution."""
    nb_succes = sum(1 for r in resultats.values() if r['execution']['succes'])
    nb_erreurs = len(resultats) - nb_succes
    duree_totale = sum(r['execution']['duree'] for r in resultats.values())
    
    html = f"""<html><head><meta charset="UTF-8"><style>
    body{{font-family:Arial;margin:20px}}
    h1{{color:#2c3e50}}
    table{{border-collapse:collapse;width:100%;margin:20px 0}}
    th{{background:#3498db;color:white;padding:10px;text-align:left}}
    td{{padding:8px;border:1px solid #ddd}}
    .ok{{background:#d4edda}}.err{{background:#f8d7da}}
    </style></head><body>
    <h1>📊 RAPPORT EXÉCUTION - {datetime.now().strftime('%d/%m/%Y %H:%M')}</h1>
    <p>✅ Succès: {nb_succes} | ❌ Erreurs: {nb_erreurs} | ⏱️ {duree_totale:.0f}s</p>
    <table><tr><th>Société</th><th>Statut</th><th>Durée</th><th>Fichiers</th></tr>"""
    
    for trigramme, info in sorted(resultats.items()):
        cls = 'ok' if info['execution']['succes'] else 'err'
        st = '✅' if info['execution']['succes'] else '❌'
        html += f"<tr class='{cls}'><td>{trigramme.upper()}</td><td>{st}</td><td>{info['execution']['duree']:.0f}s</td><td>{len(info['fichiers_excel'])}</td></tr>"
    
    html += "</table></body></html>"
    
    fichier = dossier_archive / "RAPPORT.html"
    fichier.write_text(html, encoding='utf-8')
    return fichier


def envoyer_email(fichiers_excel, rapport_html, rapport_config):
    """Envoie l'email avec tous les fichiers."""
    msg = MIMEMultipart()
    msg['From'] = f"{SMTP_CONFIG['FROM_NAME']} <{SMTP_CONFIG['FROM_EMAIL']}>"
    msg['To'] = ', '.join(DESTINATAIRES)
    msg['Subject'] = f"📊 Rapports CA - {datetime.now().strftime('%d/%m/%Y')}"
    
    corps = f"""Bonjour,

Rapports CA générés le {datetime.now().strftime('%d/%m/%Y %H:%M')}

📊 {len(fichiers_excel)} fichier(s) joints
📋 Rapport d'exécution (HTML)
⚙️ Configuration (Excel)

Cordialement"""
    
    msg.attach(MIMEText(corps, 'plain', 'utf-8'))
    
    # Attacher rapports
    for fichier in [rapport_html, rapport_config]:
        try:
            with open(fichier, 'rb') as f:
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(f.read())
                encoders.encode_base64(part)
                part.add_header('Content-Disposition', f'attachment; filename="{fichier.name}"')
                msg.attach(part)
        except:
            pass
    
    # Attacher fichiers Excel
    for fichier in fichiers_excel:
        try:
            with open(fichier, 'rb') as f:
                part = MIMEBase('application', 'vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                part.set_payload(f.read())
                encoders.encode_base64(part)
                part.add_header('Content-Disposition', f'attachment; filename="{fichier.name}"')
                msg.attach(part)
        except:
            pass
    
    try:
        context = ssl.create_default_context()
        server = smtplib.SMTP_SSL(SMTP_CONFIG['SMTP_HOST'], SMTP_CONFIG['SMTP_PORT'], context=context)
        server.login(SMTP_CONFIG['SMTP_EMAIL'], SMTP_CONFIG['SMTP_PASSWORD'])
        server.send_message(msg)
        server.quit()
        return True
    except Exception as e:
        print(f"❌ Email: {e}")
        return False


def main():
    print("="*70)
    print(f"   EXÉCUTION GLOBALE - {datetime.now().strftime('%H:%M:%S')}")
    print("="*70)
    
    # Créer dossier d'archive pour cette exécution
    dossier_archive = creer_dossier_archive()
    print(f"📁 Archive: {dossier_archive.name}")
    print("="*70)
    
    resultats = {}
    tous_fichiers = []
    
    for nom_dossier in DOSSIERS_ANALYSE:
        dossier = DOSSIER_RACINE / nom_dossier
        if not dossier.exists():
            continue
        
        trigramme = extraire_trigramme(nom_dossier)
        print(f"{trigramme.upper():6} ", end='', flush=True)
        
        config = charger_config(dossier)
        execution = executer_launcher(dossier)
        fichiers = collecter_et_archiver_fichiers(dossier, trigramme, dossier_archive)
        
        tous_fichiers.extend(fichiers)
        
        resultats[trigramme] = {
            'dossier': nom_dossier,
            'config': config,
            'execution': execution,
            'fichiers_excel': fichiers
        }
        
        print(f"{'✅' if execution['succes'] else '❌'} {execution['duree']:.0f}s | {len(fichiers)} fichiers")
    
    print("="*70)
    print("CRÉATION RAPPORTS...")
    
    rapport_config = creer_rapport_config(resultats, dossier_archive)
    rapport_html = creer_rapport_html(resultats, dossier_archive)
    
    print(f"✅ Config: {rapport_config.name}")
    print(f"✅ HTML:   {rapport_html.name}")
    
    print("="*70)
    print("ENVOI EMAIL...")
    
    succes = envoyer_email(tous_fichiers, rapport_html, rapport_config)
    
    nb_ok = sum(1 for r in resultats.values() if r['execution']['succes'])
    nb_err = len(resultats) - nb_ok
    
    print("="*70)
    print(f"✅ {nb_ok} OK | ❌ {nb_err} ERREURS | 📊 {len(tous_fichiers)} FICHIERS")
    print(f"📧 EMAIL: {'✅ ENVOYÉ' if succes else '❌ ERREUR'}")
    print(f"📁 ARCHIVE: {dossier_archive}")
    print(f"⏱️  {datetime.now().strftime('%H:%M:%S')}")
    print("="*70)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n⚠️ INTERROMPU")
        sys.exit(1)
    except Exception as e:
        print(f"\n❌ ERREUR: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)

