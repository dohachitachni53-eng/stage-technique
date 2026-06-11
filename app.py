from flask import Flask, render_template, request, redirect, url_for, session, flash 
import pymysql.cursors
import re
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime
from datetime import datetime
from flask import jsonify  # Ajoutez ceci avec vos autres imports
from datetime import datetime
from datetime import datetime, timedelta
import calendar

from flask_mail import Mail, Message
from werkzeug.security import generate_password_hash, check_password_hash
import secrets
import string
import pymysql.cursors

app = Flask(__name__)
app.secret_key = 'votre_clé_secrète_très_secure'

# Configuration MySQL
app.config['MYSQL_HOST'] = 'localhost'
app.config['MYSQL_USER'] = 'root'  # ou votre nom d'utilisateur MySQL
app.config['MYSQL_PASSWORD'] = ''  # Mot de passe si vous en avez un
app.config['MYSQL_DB'] = 'MARSAMAROC2'

# Configuration SMTP (Gmail)
app.config['MAIL_SERVER'] = 'smtp.gmail.com'
app.config['MAIL_PORT'] = 587
app.config['MAIL_USE_TLS'] = True
app.config['MAIL_USERNAME'] = 'chitachnidoha90@gmail.com'
app.config['MAIL_PASSWORD'] = 'ojei uils bzyj xsrq'
app.config['MAIL_DEFAULT_SENDER'] = 'chitachnidoha90@gmail.com'

mail = Mail(app)

# Fonction pour obtenir une connexion à la base de données
def get_db_connection():
    return pymysql.connect(
        host=app.config['MYSQL_HOST'],
        user=app.config['MYSQL_USER'],
        password=app.config['MYSQL_PASSWORD'],
        database=app.config['MYSQL_DB'],
        cursorclass=pymysql.cursors.DictCursor
    )








@app.route('/mon_compte', methods=['GET', 'POST'])
def mon_compte():
    # Vérifier que seul Mourtazik peut accéder à cette interface
    if 'loggedin' not in session or session['Matricule'] != 'J05042':  # Remplacez par le vrai matricule de Mourtazik
        return redirect(url_for('login'))
    
    connection = get_db_connection()
    message = None
    
    try:
        with connection.cursor() as cursor:
            # Récupérer les informations du compte
            cursor.execute("SELECT * FROM utilisateurs WHERE Matricule = %s", (session['Matricule'],))
            compte = cursor.fetchone()
            
            if request.method == 'POST':
                # Seul l'email peut être modifié
                nouvel_email = request.form['email']
                
                # Validation de l'email
                if not re.match(r'[^@]+@[^@]+\.[^@]+', nouvel_email):
                    message = ('danger', 'Adresse email invalide!')
                else:
                    # Mettre à jour l'email
                    cursor.execute("UPDATE utilisateurs SET email = %s WHERE Matricule = %s", 
                                 (nouvel_email, session['Matricule']))
                    connection.commit()
                    message = ('success', 'Email mis à jour avec succès!')
                    # Rafraîchir les données
                    cursor.execute("SELECT * FROM utilisateurs WHERE Matricule = %s", (session['Matricule'],))
                    compte = cursor.fetchone()
                    
    except Exception as e:
        connection.rollback()
        message = ('danger', f"Erreur: {str(e)}")
    finally:
        connection.close()
    
    return render_template('mon_compte.html', compte=compte, message=message)


@app.route('/mon_compte_fihri', methods=['GET', 'POST'])
def mon_compte_fihri():
    # Vérifier que seul Fihri peut accéder à cette interface
    if 'loggedin' not in session or session['Matricule'] != 'J05079':
        return redirect(url_for('login'))
    
    connection = get_db_connection()
    message = None
    
    try:
        with connection.cursor() as cursor:
            # Récupérer les informations du compte
            cursor.execute("SELECT * FROM utilisateurs WHERE Matricule = %s", (session['Matricule'],))
            compte = cursor.fetchone()
            
            if request.method == 'POST':
                # Seul l'email peut être modifié
                nouvel_email = request.form['email']
                
                # Validation de l'email
                if not re.match(r'[^@]+@[^@]+\.[^@]+', nouvel_email):
                    message = ('danger', 'Adresse email invalide!')
                else:
                    # Mettre à jour l'email
                    cursor.execute("UPDATE utilisateurs SET email = %s WHERE Matricule = %s", 
                                 (nouvel_email, session['Matricule']))
                    connection.commit()
                    message = ('success', 'Email mis à jour avec succès!')
                    # Rafraîchir les données
                    cursor.execute("SELECT * FROM utilisateurs WHERE Matricule = %s", (session['Matricule'],))
                    compte = cursor.fetchone()
                    
    except Exception as e:
        connection.rollback()
        message = ('danger', f"Erreur: {str(e)}")
    finally:
        connection.close()
    
    return render_template('mon_compte_fihri.html', compte=compte, message=message)


@app.route('/mon_compte_essalah', methods=['GET', 'POST'])
def mon_compte_essalah():
    # Vérifier que seul Essalah peut accéder à cette interface
    if 'loggedin' not in session or session['Matricule'] != 'J05024':
        return redirect(url_for('login'))
    
    connection = get_db_connection()
    message = None
    
    try:
        with connection.cursor() as cursor:
            # Récupérer les informations du compte
            cursor.execute("SELECT * FROM utilisateurs WHERE Matricule = %s", (session['Matricule'],))
            compte = cursor.fetchone()
            
            if request.method == 'POST':
                # Seul l'email peut être modifié
                nouvel_email = request.form['email']
                
                # Validation de l'email
                if not re.match(r'[^@]+@[^@]+\.[^@]+', nouvel_email):
                    message = ('danger', 'Adresse email invalide!')
                else:
                    # Mettre à jour l'email
                    cursor.execute("UPDATE utilisateurs SET email = %s WHERE Matricule = %s", 
                                 (nouvel_email, session['Matricule']))
                    connection.commit()
                    message = ('success', 'Email mis à jour avec succès!')
                    # Rafraîchir les données
                    cursor.execute("SELECT * FROM utilisateurs WHERE Matricule = %s", (session['Matricule'],))
                    compte = cursor.fetchone()
                    
    except Exception as e:
        connection.rollback()
        message = ('danger', f"Erreur: {str(e)}")
    finally:
        connection.close()
    
    return render_template('mon_compte_essalah.html', compte=compte, message=message)


from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from io import BytesIO
from flask import send_file

@app.route('/exporter-excel')
def exporter_excel():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    date = request.args.get('date')
    current_user = session['Matricule']
    
    # Déterminer le groupe_id en fonction de l'utilisateur connecté
    if current_user == 'J05042':  # Mourtazik
        groupe_id = 2
    elif current_user == 'J05079':  # Fihri
        groupe_id = 3
    elif current_user == 'J05024':  # Essalah
        groupe_id = 1
    else:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupérer les affectations pour la date spécifiée, groupées par shift
            cursor.execute("""
                SELECT s.nom as shift_nom, 
                       e.matricule, e.nom, e.prenom, e.fonction,
                       a.affectation_initiale, a.affectation_finale, a.observation
                FROM shifts s
                LEFT JOIN affectationsjournalieres a ON s.id = a.shift_id AND a.date = %s
                LEFT JOIN employes e ON a.employe_matricule = e.matricule AND e.groupe_id = %s
                ORDER BY s.id, 
                    CASE 
                        WHEN e.fonction = 'CHEF D''ESCALE' THEN 1
                        WHEN e.fonction = 'CEL' THEN 2
                        WHEN e.fonction = 'CER' THEN 3
                        WHEN e.fonction IN ('CE', 'CP') THEN 4
                        WHEN e.fonction = 'DOCKER' THEN 5
                        WHEN e.fonction = 'PESEUR' THEN 6
                        ELSE 7
                    END,
                    e.nom, e.prenom
            """, (date, groupe_id))
            affectations = cursor.fetchall()
            
            if not affectations:
                flash('Aucune donnée trouvée pour cette date', 'warning')
                return redirect(url_for('historique_affectations', date=date))
            
            # Créer un nouveau classeur Excel
            wb = Workbook()
            ws = wb.active
            ws.title = f"Affectations {date}"
            
            # Titre
            ws.merge_cells('A1:H1')
            title_cell = ws['A1']
            title_cell.value = f"AFFECTATIONS DU PERSONNEL - {date}"
            title_cell.font = Font(bold=True, size=14)
            title_cell.alignment = Alignment(horizontal='center')
            
            # En-têtes
            headers = ['Shift', 'Matricule', 'Nom', 'Prénom', 'Fonction', 'Affectation Initiale', 'Affectation Finale', 'Observation']
            ws.append(headers)
            
            # Style des en-têtes
            for col in range(1, len(headers) + 1):
                cell = ws.cell(row=2, column=col)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='center')
                cell.fill = PatternFill(start_color='D3D3D3', end_color='D3D3D3', fill_type='solid')
            
            # Ajouter les données
            for aff in affectations:
                if aff['matricule']:  # Vérifier si l'affectation existe
                    ws.append([
                        aff['shift_nom'],
                        aff['matricule'],
                        aff['nom'],
                        aff['prenom'],
                        aff['fonction'],
                        aff['affectation_initiale'] or '',
                        aff['affectation_finale'] or '',
                        aff['observation'] or ''
                    ])
            
            # Ajuster la largeur des colonnes (version corrigée)
            for col_idx in range(1, len(headers) + 1):
                max_length = 0
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=col_idx, max_col=col_idx):
                    for cell in row:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                adjusted_width = (max_length + 2) * 1.2
                ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width
            
            # Ajouter des bordures
            thin_border = Border(left=Side(style='thin'), 
                               right=Side(style='thin'), 
                               top=Side(style='thin'), 
                               bottom=Side(style='thin'))
            
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=len(headers)):
                for cell in row:
                    cell.border = thin_border
            
            # Sauvegarder dans un buffer
            buffer = BytesIO()
            wb.save(buffer)
            buffer.seek(0)
            
            # Envoyer le fichier
            return send_file(
                buffer,
                as_attachment=True,
                download_name=f"Affectations_{date}.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
    finally:
        connection.close()




@app.route('/exporter-excel-fihri')
def exporter_excel_fihri():
    if 'loggedin' not in session or session['Matricule'] != 'J05079':
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('login'))
    
    date = request.args.get('date')
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupérer les affectations pour le groupe C (Fihri)
            cursor.execute("""
                SELECT s.nom as shift_nom, 
                       e.matricule, e.nom, e.prenom, e.fonction,
                       a.affectation_initiale, a.affectation_finale, a.observation
                FROM shifts s
                LEFT JOIN affectationsjournalieres a ON s.id = a.shift_id AND a.date = %s
                LEFT JOIN employes e ON a.employe_matricule = e.matricule AND e.groupe_id = 3
                ORDER BY s.id, 
                    CASE 
                        WHEN e.fonction = 'CHEF D''ESCALE' THEN 1
                        WHEN e.fonction = 'CEL' THEN 2
                        WHEN e.fonction = 'CER' THEN 3
                        WHEN e.fonction IN ('CE', 'CP') THEN 4
                        WHEN e.fonction = 'DOCKER' THEN 5
                        WHEN e.fonction = 'PESEUR' THEN 6
                        ELSE 7
                    END,
                    e.nom, e.prenom
            """, (date,))
            affectations = cursor.fetchall()
            
            if not affectations:
                flash('Aucune donnée trouvée pour cette date', 'warning')
                return redirect(url_for('historique_affectations', date=date))
            
            # Création du fichier Excel
            wb = Workbook()
            ws = wb.active
            ws.title = f"Affectations Groupe C {date}"
            
            # Titre
            ws.merge_cells('A1:H1')
            title_cell = ws['A1']
            title_cell.value = f"AFFECTATIONS DU PERSONNEL - GROUPE C - {date}"
            title_cell.font = Font(bold=True, size=14)
            title_cell.alignment = Alignment(horizontal='center')
            
            # En-têtes
            headers = ['Shift', 'Matricule', 'Nom', 'Prénom', 'Fonction', 'Affectation Initiale', 'Affectation Finale', 'Observation']
            ws.append(headers)
            
            # Style des en-têtes
            for col in range(1, len(headers) + 1):
                cell = ws.cell(row=2, column=col)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='center')
                cell.fill = PatternFill(start_color='D3D3D3', end_color='D3D3D3', fill_type='solid')
            
            # Ajouter les données
            for aff in affectations:
                if aff['matricule']:
                    ws.append([
                        aff['shift_nom'],
                        aff['matricule'],
                        aff['nom'],
                        aff['prenom'],
                        aff['fonction'],
                        aff['affectation_initiale'] or '',
                        aff['affectation_finale'] or '',
                        aff['observation'] or ''
                    ])
            
            # Ajustement des colonnes
            for col_idx in range(1, len(headers) + 1):
                max_length = 0
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=col_idx, max_col=col_idx):
                    for cell in row:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                adjusted_width = (max_length + 2) * 1.2
                ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width
            
            # Bordures
            thin_border = Border(left=Side(style='thin'), 
                               right=Side(style='thin'), 
                               top=Side(style='thin'), 
                               bottom=Side(style='thin'))
            
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=len(headers)):
                for cell in row:
                    cell.border = thin_border
            
            # Envoi du fichier
            buffer = BytesIO()
            wb.save(buffer)
            buffer.seek(0)
            
            return send_file(
                buffer,
                as_attachment=True,
                download_name=f"Affectations_GroupeC_{date}.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
    finally:
        connection.close()





@app.route('/exporter-excel-essalah')
def exporter_excel_essalah():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    date = request.args.get('date')
    current_user = session['Matricule']
    
    # Vérifier que l'utilisateur est autorisé (Essalah ou admin)
    if current_user not in ['J05024', 'J05042', 'J05079']:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    # Groupe_id pour Essalah est 1
    groupe_id = 1
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupérer les affectations pour la date spécifiée, groupées par shift
            cursor.execute("""
                SELECT s.nom as shift_nom, 
                       e.matricule, e.nom, e.prenom, e.fonction,
                       a.affectation_initiale, a.affectation_finale, a.observation
                FROM shifts s
                LEFT JOIN affectationsjournalieres a ON s.id = a.shift_id AND a.date = %s
                LEFT JOIN employes e ON a.employe_matricule = e.matricule AND e.groupe_id = %s
                ORDER BY s.id, 
                    CASE 
                        WHEN e.fonction = 'CHEF D''ESCALE' THEN 1
                        WHEN e.fonction = 'CEL' THEN 2
                        WHEN e.fonction = 'CER' THEN 3
                        WHEN e.fonction IN ('CE', 'CP') THEN 4
                        WHEN e.fonction = 'DOCKER' THEN 5
                        WHEN e.fonction = 'PESEUR' THEN 6
                        ELSE 7
                    END,
                    e.nom, e.prenom
            """, (date, groupe_id))
            affectations = cursor.fetchall()
            
            if not affectations:
                flash('Aucune donnée trouvée pour cette date', 'warning')
                return redirect(url_for('historique_affectations', date=date))
            
            # Créer un nouveau classeur Excel
            wb = Workbook()
            ws = wb.active
            ws.title = f"Affectations {date}"
            
            # Titre
            ws.merge_cells('A1:H1')
            title_cell = ws['A1']
            title_cell.value = f"AFFECTATIONS DU PERSONNEL GROUPE A - {date}"
            title_cell.font = Font(bold=True, size=14)
            title_cell.alignment = Alignment(horizontal='center')
            
            # Sous-titre
            ws.merge_cells('A2:H2')
            subtitle_cell = ws['A2']
            subtitle_cell.value = "Chef d'escale: Rachid Essalah"
            subtitle_cell.font = Font(bold=True, size=12)
            subtitle_cell.alignment = Alignment(horizontal='center')
            
            # En-têtes
            headers = ['Shift', 'Matricule', 'Nom', 'Prénom', 'Fonction', 
                      'Affectation Initiale (10/12/13/16N/16S)', 
                      'Affectation Finale (10/12/13/16N/16S)', 
                      'Observation']
            ws.append(headers)
            
            # Style des en-têtes
            for col in range(1, len(headers) + 1):
                cell = ws.cell(row=3, column=col)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='center')
                cell.fill = PatternFill(start_color='D3D3D3', end_color='D3D3D3', fill_type='solid')
            
            # Ajouter les données
            for aff in affectations:
                if aff['matricule']:  # Vérifier si l'affectation existe
                    ws.append([
                        aff['shift_nom'],
                        aff['matricule'],
                        aff['nom'],
                        aff['prenom'],
                        aff['fonction'],
                        aff['affectation_initiale'] or '',
                        aff['affectation_finale'] or '',
                        aff['observation'] or ''
                    ])
            
            # Ajuster la largeur des colonnes
            for col_idx in range(1, len(headers) + 1):
                max_length = 0
                for row in ws.iter_rows(min_row=3, max_row=ws.max_row, min_col=col_idx, max_col=col_idx):
                    for cell in row:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                adjusted_width = (max_length + 2) * 1.2
                ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width
            
            # Ajouter des bordures
            thin_border = Border(left=Side(style='thin'), 
                               right=Side(style='thin'), 
                               top=Side(style='thin'), 
                               bottom=Side(style='thin'))
            
            for row in ws.iter_rows(min_row=3, max_row=ws.max_row, min_col=1, max_col=len(headers)):
                for cell in row:
                    cell.border = thin_border
            
            # Sauvegarder dans un buffer
            buffer = BytesIO()
            wb.save(buffer)
            buffer.seek(0)
            
            # Envoyer le fichier
            return send_file(
                buffer,
                as_attachment=True,
                download_name=f"Affectations_GroupeA_{date}.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
    finally:
        connection.close()






@app.route('/', methods=['GET', 'POST'])
def login():
    if request.method == 'POST' and 'Matricule' in request.form and 'MotdePasse' in request.form:
        Matricule = request.form['Matricule']
        MotdePasse = request.form['MotdePasse']
        
        connection = get_db_connection()
        try:
            with connection.cursor() as cursor:
                cursor.execute('SELECT * FROM utilisateurs WHERE Matricule = %s', (Matricule,))
                account = cursor.fetchone()
                
                if account:
                    if check_password_hash(account['MotdePasse'], MotdePasse):
                        session['loggedin'] = True
                        session['ID'] = account['ID']
                        session['Matricule'] = account['Matricule']
                        session['nom'] = account['nom']
                        session['Role'] = account['Role']
                        return redirect(url_for('dashboard')) 
                    else:
                        flash('Matricule ou mot de passe incorrect!', 'danger')
                else:
                    flash('Matricule ou mot de passe incorrect!', 'danger')
        finally:
            connection.close()
    
    return render_template('login.html')

@app.route('/forgot_password', methods=['GET', 'POST'])
def forgot_password():
    if request.method == 'POST':
        email = request.form['email']
        
        connection = get_db_connection()
        try:
            with connection.cursor() as cursor:
                cursor.execute('SELECT * FROM utilisateurs WHERE email = %s', (email,))
                user = cursor.fetchone()
                
                if user:
                    # Générer un token sécurisé
                    token = ''.join(secrets.choice(string.ascii_letters + string.digits) for _ in range(32))
                    
                    # Stocker le token dans la base de données
                    cursor.execute('UPDATE utilisateurs SET reset_token = %s WHERE email = %s', (token, email))
                    connection.commit()
                    
                    # Envoyer l'email
                    send_reset_email(user['email'], token)
                    
                    flash('Un email de réinitialisation a été envoyé. Vérifiez votre boîte mail.', 'success')
                    return redirect(url_for('login'))
                else:
                    flash('Aucun compte trouvé avec cette adresse email.', 'danger')
        finally:
            connection.close()
    
    return render_template('forgot_password.html')

@app.route('/reset_password/<token>', methods=['GET', 'POST'])
def reset_password(token):
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            cursor.execute('SELECT * FROM utilisateurs WHERE reset_token = %s', (token,))
            user = cursor.fetchone()
            
            if not user:
                flash('Lien invalide ou expiré.', 'danger')
                return redirect(url_for('forgot_password'))
            
            if request.method == 'POST':
                new_password = request.form['password']
                confirm_password = request.form['confirm_password']
                
                if new_password != confirm_password:
                    flash('Les mots de passe ne correspondent pas.', 'danger')
                    return redirect(request.url)
                
                # Mettre à jour le mot de passe
                hashed_password = generate_password_hash(new_password)
                cursor.execute('UPDATE utilisateurs SET MotdePasse = %s, reset_token = NULL WHERE ID = %s', 
                             (hashed_password, user['ID']))
                connection.commit()
                
                flash('Votre mot de passe a été réinitialisé avec succès. Vous pouvez maintenant vous connecter.', 'success')
                return redirect(url_for('login'))
    finally:
        connection.close()
    
    return render_template('reset_password.html', token=token)

def send_reset_email(email, token):
    msg = Message('Réinitialisation de votre mot de passe - Marsa Maroc',
                  recipients=[email])
    
    reset_url = url_for('reset_password', token=token, _external=True)
    
    msg.body = f'''Bonjour,

Vous avez demandé à réinitialiser votre mot de passe pour le portail Marsa Maroc.

Pour définir un nouveau mot de passe, veuillez cliquer sur le lien suivant :
{reset_url}

Ce lien expirera après utilisation.

Si vous n'avez pas demandé cette réinitialisation, veuillez ignorer cet email.

Cordialement,
L'équipe Marsa Maroc
'''
    mail.send(msg)

@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        Matricule = request.form['Matricule']
        email = request.form['email']
        nom = request.form['nom']
        prenom = request.form['prenom']
        MotdePasse = request.form['MotdePasse']
        Role = 'user'  # Rôle par défaut
        
        connection = get_db_connection()
        try:
            with connection.cursor() as cursor:
                cursor.execute('SELECT * FROM utilisateurs WHERE Matricule = %s', (Matricule,))
                account = cursor.fetchone()
                
                if account:
                    flash('Ce matricule existe déjà!', 'danger')
                elif not re.match(r'[^@]+@[^@]+\.[^@]+', email):
                    flash('Adresse email invalide!', 'danger')
                elif not Matricule or not MotdePasse or not email or not nom or not prenom:
                    flash('Veuillez remplir tous les champs!', 'danger')
                else:
                    # Hachage du mot de passe avant stockage
                    hashed_password = generate_password_hash(MotdePasse)
                    cursor.execute('INSERT INTO utilisateurs (Matricule, email, nom, prenom, MotdePasse, Role) VALUES (%s, %s, %s, %s, %s, %s)', 
                                 (Matricule, email, nom, prenom, hashed_password, Role))
                    connection.commit()
                    flash('Compte créé avec succès! Vous pouvez maintenant vous connecter.', 'success')
                    return redirect(url_for('login'))
        finally:
            connection.close()
    
    return render_template('register.html')









@app.route('/logout')
def logout():
    session.pop('loggedin', None)
    session.pop('ID', None)
    session.pop('Matricule', None)
    session.pop('nom', None)
    session.pop('Role', None)
    return redirect(url_for('login'))




# Ajoutez cette route APRÈS toutes vos routes existantes mais AVANT le if __name__ == '__main__':

@app.route('/dashboard')
def dashboard():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    return render_template('dashboard.html', username=session['nom'])




@app.route('/mourtazik')
def mourtazik_interface():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    if session['Matricule'] not in ['J05042', 'J05079', 'J05024']:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    shift_id = request.args.get('shift')
    date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
    reset = request.args.get('reset', 'false').lower() == 'true'
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupération des employés
            cursor.execute("""
                SELECT matricule, nom, prenom, fonction 
                FROM employes 
                WHERE groupe_id = 2 
                ORDER BY 
                    CASE 
                        WHEN fonction = 'CHEF D''ESCALE' THEN 1
                        WHEN fonction = 'CEL' THEN 2
                        WHEN fonction = 'CER' THEN 3
                        WHEN fonction IN ('CE', 'CP') THEN 4
                        WHEN fonction = 'DOCKER' THEN 5
                        WHEN fonction = 'PESEUR' THEN 6
                        ELSE 7
                    END,
                    nom, prenom
            """)
            employes = cursor.fetchall()
            
            # Récupération des shifts
            cursor.execute("SELECT id, nom FROM shifts")
            shifts = cursor.fetchall()
            
            if not shift_id and shifts:
                shift_id = shifts[0]['id']
            
            # Vérifier le statut de blocage
            cursor.execute("""
                SELECT locked 
                FROM affectations_bloques 
                WHERE date = %s AND shift_id = %s
            """, (date, shift_id))
            bloque_result = cursor.fetchone()
            bloque = bloque_result['locked'] if bloque_result else False
            
            # Charger les affectations existantes seulement si pas de reset
            affectations = {}
            if not reset:
                cursor.execute("""
                    SELECT a.employe_matricule, a.affectation_initiale, 
                           a.affectation_finale, a.observation
                    FROM affectationsjournalieres a
                    WHERE a.date = %s AND a.shift_id = %s
                """, (date, shift_id))
                affectations = {row['employe_matricule']: row for row in cursor.fetchall()}
            
    finally:
        connection.close()
    
    return render_template('mourtazik.html', 
                         employes=employes,
                         shifts=shifts,
                         today=date,
                         selected_shift=int(shift_id) if shift_id else None,
                         affectations=affectations,
                         bloque_global=bloque,
                         current_user=session['Matricule'])




@app.route('/enregistrer-affectations', methods=['POST'])
def enregistrer_affectations():
    if 'loggedin' not in session or session['Matricule'] not in ['J05042', 'J05079', 'J05024']:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('login'))
    
    current_user = session['Matricule']
    shift = request.form.get('shift')
    date = request.form.get('date')
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Vérifier si le shift est bloqué
            cursor.execute("""
                SELECT locked 
                FROM affectations_bloques 
                WHERE date = %s AND shift_id = %s
            """, (date, shift))
            bloque_result = cursor.fetchone()
            bloque = bloque_result['locked'] if bloque_result else False

            if bloque:
                # Mode Mourtazik - seulement mise à jour des finales et observations
                if current_user == 'J05042':
                    for key in request.form:
                        if key.endswith('_finale') or key.endswith('_obs'):
                            matricule = key.split('_')[0]
                            valeur = request.form.get(key, '').strip()
                            
                            # Vérifier d'abord si une entrée existe
                            cursor.execute("""
                                SELECT 1 FROM affectationsjournalieres
                                WHERE date = %s AND shift_id = %s AND employe_matricule = %s
                            """, (date, shift, matricule))
                            exists = cursor.fetchone()
                            
                            if exists:
                                cursor.execute("""
                                    UPDATE affectationsjournalieres 
                                    SET {} = %s 
                                    WHERE date = %s AND shift_id = %s AND employe_matricule = %s
                                """.format('affectation_finale' if 'finale' in key else 'observation'), 
                                (valeur, date, shift, matricule))
                            else:
                                # Créer une nouvelle entrée si elle n'existe pas
                                initiale = request.form.get(f"{matricule}_initiale", '').strip()
                                finale = request.form.get(f"{matricule}_finale", '').strip()
                                obs = request.form.get(f"{matricule}_obs", '').strip()
                                
                                cursor.execute("""
                                    INSERT INTO affectationsjournalieres 
                                    (date, employe_matricule, shift_id, affectation_initiale, affectation_finale, observation)
                                    VALUES (%s, %s, %s, %s, %s, %s)
                                """, (date, matricule, shift, initiale, finale, obs))
                    
                    # Après enregistrement par Mourtazik, débloquer
                    cursor.execute("""
                        DELETE FROM affectations_bloques 
                        WHERE date = %s AND shift_id = %s
                    """, (date, shift))
                    
                    flash('Affectations finales enregistrées et débloquées!', 'success')
                else:
                    flash("Modification impossible après blocage - Seul Mourtazik peut modifier", 'danger')
            else:
                # Mode Fihri/Essalah - nouvelle insertion ou mise à jour
                for key in request.form:
                    if key.endswith('_initiale'):
                        matricule = key.replace('_initiale', '')
                        initiale = request.form.get(key, '').strip()
                        finale = request.form.get(f"{matricule}_finale", '').strip()
                        obs = request.form.get(f"{matricule}_obs", '').strip()
                        
                        # Vérifier si les champs sont remplis
                        if initiale or finale or obs:
                            cursor.execute("""
                                INSERT INTO affectationsjournalieres 
                                (date, employe_matricule, shift_id, affectation_initiale, affectation_finale, observation)
                                VALUES (%s, %s, %s, %s, %s, %s)
                                ON DUPLICATE KEY UPDATE 
                                    affectation_initiale = VALUES(affectation_initiale),
                                    affectation_finale = VALUES(affectation_finale),
                                    observation = VALUES(observation)
                            """, (date, matricule, shift, initiale, finale, obs))
                
                # Si c'est Fihri ou Essalah qui enregistre, bloquer le shift
                if current_user in ['J05079', 'J05024']:
                    cursor.execute("""
                        INSERT INTO affectations_bloques (date, shift_id, locked)
                        VALUES (%s, %s, 1)
                        ON DUPLICATE KEY UPDATE locked = 1
                    """, (date, shift))
                
                flash('Affectations enregistrées et bloquées pour validation!', 'success')
            
            connection.commit()
            
    except Exception as e:
        connection.rollback()
        flash(f"Erreur lors de l'enregistrement: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('mourtazik_interface', shift=shift, date=date))

@app.route('/historique-affectations')
def historique_affectations():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    date = request.args.get('date')
    current_user = session['Matricule']
    
    # Déterminer le groupe_id en fonction de l'utilisateur connecté
    if current_user == 'J05042':  # Mourtazik
        groupe_id = 2
    elif current_user == 'J05079':  # Fihri
        groupe_id = 3
    elif current_user == 'J05024':  # Essalah
        groupe_id = 1  # Supposons que Essalah est groupe 1, ajustez si nécessaire
    else:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupérer les affectations pour la date spécifiée, groupées par shift
            cursor.execute("""
                SELECT s.nom as shift_nom, a.*, e.nom, e.prenom, e.fonction 
                FROM affectationsjournalieres a
                JOIN shifts s ON a.shift_id = s.id
                JOIN employes e ON a.employe_matricule = e.matricule
                WHERE a.date = %s AND e.groupe_id = %s
                ORDER BY s.id, 
                    CASE 
                        WHEN e.fonction = 'CHEF D''ESCALE' THEN 1
                        WHEN e.fonction = 'CEL' THEN 2
                        WHEN e.fonction = 'CER' THEN 3
                        WHEN e.fonction IN ('CE', 'CP') THEN 4
                        WHEN e.fonction = 'DOCKER' THEN 5
                        WHEN e.fonction = 'PESEUR' THEN 6
                        ELSE 7
                    END,
                    e.nom, e.prenom
            """, (date, groupe_id))
            affectations = cursor.fetchall()
            
            if not affectations:
                return "<p>Aucune donnée trouvée pour cette date.</p>"
            
            # Organiser les données par shift
            shifts_data = {}
            for aff in affectations:
                if aff['shift_nom'] not in shifts_data:
                    shifts_data[aff['shift_nom']] = []
                shifts_data[aff['shift_nom']].append(aff)
            
            # Générer le HTML avec un titre personnalisé
            user_title = ""
            if current_user == 'J05042':
                user_title = "Mourtazik"
            elif current_user == 'J05079':
                user_title = "Fihri"
            elif current_user == 'J05024':
                user_title = "Essalah"
            
            html = f"""
            <div class="mb-3">
                <h3>Historique des Affectations - {user_title}</h3>
                <p class="text-muted">Date: {date}</p>
            </div>
            """
            
            for shift_nom, data in shifts_data.items():
                html += f"""
                <div class="mb-4">
                    <h4>Shift: {shift_nom}</h4>
                    <table class="table table-bordered">
                        <thead class="table-dark">
                            <tr>
                                <th>Matricule</th>
                                <th>Nom/Prénom</th>
                                <th>Fonction</th>
                                <th>Affectation Initiale</th>
                                <th>Affectation Finale</th>
                                <th>Observation</th>
                            </tr>
                        </thead>
                        <tbody>
                """
                
                for aff in data:
                    html += f"""
                    <tr>
                        <td>{aff['employe_matricule']}</td>
                        <td>{aff['nom']} {aff['prenom']}</td>
                        <td>{aff['fonction']}</td>
                        <td>{aff['affectation_initiale'] or '-'}</td>
                        <td>{aff['affectation_finale'] or '-'}</td>
                        <td>{aff['observation'] or '-'}</td>
                    </tr>
                    """
                
                html += """
                        </tbody>
                    </table>
                </div>
                """
            
            return html
    finally:
        connection.close()





@app.route('/fihri')
def fihri_interface():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    if session['Matricule'] not in ['J05079', 'J05042', 'J05024']:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    shift_id = request.args.get('shift')
    date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
    reset = request.args.get('reset', 'false').lower() == 'true'
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupération des employés du groupe C
            cursor.execute("""
                SELECT matricule, nom, prenom, fonction 
                FROM employes 
                WHERE groupe_id = 3 
                ORDER BY 
                    CASE 
                        WHEN fonction = 'CHEF D''ESCALE' THEN 1
                        WHEN fonction = 'CEL' THEN 2
                        WHEN fonction = 'CER' THEN 3
                        WHEN fonction IN ('CE', 'CP') THEN 4
                        WHEN fonction = 'DOCKER' THEN 5
                        WHEN fonction = 'PESEUR' THEN 6
                        ELSE 7
                    END,
                    nom, prenom
            """)
            employes = cursor.fetchall()
            
            # Récupération des shifts
            cursor.execute("SELECT id, nom FROM shifts")
            shifts = cursor.fetchall()
            
            if not shift_id and shifts:
                shift_id = shifts[0]['id']
            
            # Vérifier le statut de blocage
            cursor.execute("""
                SELECT locked 
                FROM affectations_bloques 
                WHERE date = %s AND shift_id = %s
            """, (date, shift_id))
            bloque_result = cursor.fetchone()
            bloque = bloque_result['locked'] if bloque_result else False
            
            # Charger les affectations existantes seulement si pas de reset
            affectations = {}
            if not reset:
                cursor.execute("""
                    SELECT a.employe_matricule, a.affectation_initiale, 
                           a.affectation_finale, a.observation
                    FROM affectationsjournalieres a
                    WHERE a.date = %s AND a.shift_id = %s
                """, (date, shift_id))
                affectations = {row['employe_matricule']: row for row in cursor.fetchall()}
            
    finally:
        connection.close()
    
    return render_template('fihri.html', 
                         employes=employes,
                         shifts=shifts,
                         today=date,
                         selected_shift=int(shift_id) if shift_id else None,
                         affectations=affectations,
                         bloque_global=bloque,
                         current_user=session['Matricule'])

@app.route('/enregistrer-affectations-fihri', methods=['POST'])
def enregistrer_affectations_fihri():
    if 'loggedin' not in session or session['Matricule'] not in ['J05079', 'J05042', 'J05024']:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('login'))
    
    current_user = session['Matricule']
    shift = request.form.get('shift')
    date = request.form.get('date')
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Vérifier si le shift est bloqué
            cursor.execute("""
                SELECT locked 
                FROM affectations_bloques 
                WHERE date = %s AND shift_id = %s
            """, (date, shift))
            bloque_result = cursor.fetchone()
            bloque = bloque_result['locked'] if bloque_result else False

            if current_user == 'J05079':  # Fihri
                if not bloque:
                    flash("Vous ne pouvez modifier que les shifts bloqués", 'danger')
                    return redirect(url_for('fihri_interface', shift=shift, date=date))
                
                # Mise à jour seulement des finales et observations
                for key in request.form:
                    if key.endswith('_finale') or key.endswith('_obs'):
                        matricule = key.split('_')[0]
                        valeur = request.form.get(key, '').strip()
                        
                        cursor.execute("""
                            UPDATE affectationsjournalieres 
                            SET {} = %s 
                            WHERE date = %s AND shift_id = %s AND employe_matricule = %s
                        """.format('affectation_finale' if 'finale' in key else 'observation'), 
                        (valeur, date, shift, matricule))
                
                # Débloquer après enregistrement
                cursor.execute("""
                    DELETE FROM affectations_bloques 
                    WHERE date = %s AND shift_id = %s
                """, (date, shift))
                
                flash('Affectations finales enregistrées et débloquées!', 'success')
            
            else:  # Mourtazik ou Essalah
                if bloque:
                    flash("Modification impossible après blocage", 'danger')
                    return redirect(url_for('fihri_interface', shift=shift, date=date))
                
                # Enregistrement des affectations initiales
                for key in request.form:
                    if key.endswith('_initiale'):
                        matricule = key.replace('_initiale', '')
                        initiale = request.form.get(key, '').strip()
                        finale = request.form.get(f"{matricule}_finale", '').strip()
                        obs = request.form.get(f"{matricule}_obs", '').strip()
                        
                        cursor.execute("""
                            INSERT INTO affectationsjournalieres 
                            (date, employe_matricule, shift_id, affectation_initiale, affectation_finale, observation)
                            VALUES (%s, %s, %s, %s, %s, %s)
                            ON DUPLICATE KEY UPDATE 
                                affectation_initiale = VALUES(affectation_initiale),
                                affectation_finale = VALUES(affectation_finale),
                                observation = VALUES(observation)
                        """, (date, matricule, shift, initiale, finale, obs))
                
                # Bloquer après enregistrement
                cursor.execute("""
                    INSERT INTO affectations_bloques (date, shift_id, locked)
                    VALUES (%s, %s, 1)
                    ON DUPLICATE KEY UPDATE locked = 1
                """, (date, shift))
                
                flash('Affectations initiales enregistrées et bloquées pour validation!', 'success')
            
            connection.commit()
            
    except Exception as e:
        connection.rollback()
        flash(f"Erreur lors de l'enregistrement: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('fihri_interface', shift=shift, date=date))
    
from datetime import datetime, timedelta
from flask import Flask, render_template, session, redirect, url_for, request, flash
import pymysql

# Ajouter un filtre pour convertir une string en date
@app.template_filter('string_to_date')
def string_to_date(s):
    return datetime.strptime(s, '%Y-%m-%d').date()

@app.route('/calendrier-absences')
def calendrier_absences():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    # Vérification des autorisations
    if session['Matricule'] not in ['J05079', 'J05042', 'J05024']:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    # Récupération de l'année sélectionnée
    annee = request.args.get('annee', default=datetime.now().year, type=int)
    mois_selectionne = request.args.get('mois', default=datetime.now().month, type=int)
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupérer uniquement les employés de Fihri (groupe C)
            cursor.execute("""
                SELECT e.matricule, e.nom, e.prenom, e.fonction, g.nom as groupe_nom 
                FROM employes e
                JOIN groupes g ON e.groupe_id = g.id
                WHERE g.nom = 'C'
                ORDER BY e.nom, e.prenom
            """)
            employes = cursor.fetchall()
            
            # Récupérer les absences pour l'année sélectionnée (groupe C seulement)
            cursor.execute("""
                SELECT a.date, a.employe_matricule, a.affectation_finale
                FROM affectationsjournalieres a
                JOIN employes e ON a.employe_matricule = e.matricule
                JOIN groupes g ON e.groupe_id = g.id
                WHERE YEAR(a.date) = %s 
                AND g.nom = 'C'
                AND a.affectation_finale IN ('RH', 'CA', 'AT', 'F', 'M', 'CN', 'MAL', 'RC')
                ORDER BY a.date
            """, (annee,))
            absences = cursor.fetchall()
            
    finally:
        connection.close()
    
    # Le reste du code reste inchangé...
    types_absences = {
        'RH': 'Repos Hebdomadaire (RH)',
        'CA': 'Congé Administratif (CA)',
        'AT': 'Accident de Travail (AT)',
        'F': 'Formation (F)',
        'M': 'Mission (M)',
        'CN': 'Congé Naissance (CN)',
        'MAL': 'Maladie (MAL)',
        'RC': 'Repos Complémentaire (RC)'
    }
    
    calendrier_data = {}
    
    for emp in employes:
        calendrier_data[emp['matricule']] = {
            'nom': f"{emp['nom']} {emp['prenom']}",
            'fonction': emp['fonction'],
            'groupe': emp['groupe_nom'],
            'absences': {}
        }
    
    for absence in absences:
        matricule = absence['employe_matricule']
        date_str = absence['date'].strftime('%Y-%m-%d')
        code_absence = absence['affectation_finale']
        if matricule in calendrier_data and code_absence in types_absences:
            calendrier_data[matricule]['absences'][date_str] = types_absences[code_absence]
    
    employes_avec_repos = [e for e in employes if calendrier_data[e['matricule']]['absences']]
    
    mois_fr = [
        'Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin',
        'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'
    ]
    
    mois_liste = []
    for mois in range(1, 13):
        mois_date = datetime(int(annee), mois, 1)
        dernier_jour = (mois_date.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)
        mois_liste.append({
            'numero': mois,
            'nom': mois_fr[mois-1],
            'jours': dernier_jour.day,
            'selected': mois == mois_selectionne
        })
    
    now = datetime.now()
    annees_disponibles = list(range(now.year - 2, now.year + 3))
    
    return render_template('calendrier_absences.html',
                         annee=int(annee),
                         mois_selectionne=int(mois_selectionne),
                         mois_liste=mois_liste,
                         calendrier_data=calendrier_data,
                         employes=employes_avec_repos,
                         annees_disponibles=annees_disponibles)
                         




@app.route('/essalah')
def essalah_interface():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    chefs_autorises = ['J05024', 'J05042', 'J05079']
    if session.get('Matricule') not in chefs_autorises:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    shift_id = request.args.get('shift')
    date = request.args.get('date', datetime.now().strftime('%Y-%m-%d'))
    reset = request.args.get('reset', 'false').lower() == 'true'
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupération des employés du groupe A
            cursor.execute("""
                SELECT matricule, nom, prenom, fonction 
                FROM employes 
                WHERE groupe_id = 1 
                ORDER BY 
                    CASE 
                        WHEN fonction = 'CHEF D''ESCALE' THEN 1
                        WHEN fonction = 'CEL' THEN 2
                        WHEN fonction = 'CER' THEN 3
                        WHEN fonction IN ('CE', 'CP') THEN 4
                        WHEN fonction = 'DOCKER' THEN 5
                        WHEN fonction = 'PESEUR' THEN 6
                        ELSE 7
                    END,
                    nom, prenom
            """)
            employes = cursor.fetchall()
            
            # Récupération des shifts
            cursor.execute("SELECT id, nom FROM shifts")
            shifts = cursor.fetchall()
            
            if not shift_id and shifts:
                shift_id = shifts[0]['id']
            
            # Vérifier le statut de blocage
            cursor.execute("""
                SELECT locked 
                FROM affectations_bloques 
                WHERE date = %s AND shift_id = %s
            """, (date, shift_id))
            bloque_result = cursor.fetchone()
            bloque = bloque_result['locked'] if bloque_result else False
            
            # Charger les affectations existantes seulement si pas de reset
            affectations = {}
            if not reset:
                cursor.execute("""
                    SELECT a.employe_matricule, a.affectation_initiale, 
                           a.affectation_finale, a.observation
                    FROM affectationsjournalieres a
                    WHERE a.date = %s AND a.shift_id = %s
                """, (date, shift_id))
                affectations = {row['employe_matricule']: row for row in cursor.fetchall()}
            
    finally:
        connection.close()
    
    return render_template('essalah.html', 
                         employes=employes,
                         shifts=shifts,
                         today=date,
                         selected_shift=int(shift_id) if shift_id else None,
                         affectations=affectations,
                         bloque_global=bloque,
                         current_user=session['Matricule'])

@app.route('/enregistrer-affectations-essalah', methods=['POST'])
def enregistrer_affectations_essalah():
    if 'loggedin' not in session or session['Matricule'] not in ['J05024', 'J05042', 'J05079']:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('login'))
    
    current_user = session['Matricule']
    shift = request.form.get('shift')
    date = request.form.get('date')
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Vérifier si le shift est bloqué
            cursor.execute("""
                SELECT locked 
                FROM affectations_bloques 
                WHERE date = %s AND shift_id = %s
            """, (date, shift))
            bloque_result = cursor.fetchone()
            bloque = bloque_result['locked'] if bloque_result else False

            if bloque:
                # Mode Essalah - seulement mise à jour des finales et observations
                if current_user == 'J05024':  # Essalah
                    for key in request.form:
                        if key.endswith('_finale') or key.endswith('_obs'):
                            matricule = key.split('_')[0]
                            valeur = request.form.get(key, '').strip()
                            
                            # Vérifier d'abord si une entrée existe
                            cursor.execute("""
                                SELECT 1 FROM affectationsjournalieres
                                WHERE date = %s AND shift_id = %s AND employe_matricule = %s
                            """, (date, shift, matricule))
                            exists = cursor.fetchone()
                            
                            if exists:
                                cursor.execute("""
                                    UPDATE affectationsjournalieres 
                                    SET {} = %s 
                                    WHERE date = %s AND shift_id = %s AND employe_matricule = %s
                                """.format('affectation_finale' if 'finale' in key else 'observation'), 
                                (valeur, date, shift, matricule))
                            else:
                                # Créer une nouvelle entrée si elle n'existe pas
                                initiale = request.form.get(f"{matricule}_initiale", '').strip()
                                finale = request.form.get(f"{matricule}_finale", '').strip()
                                obs = request.form.get(f"{matricule}_obs", '').strip()
                                
                                cursor.execute("""
                                    INSERT INTO affectationsjournalieres 
                                    (date, employe_matricule, shift_id, affectation_initiale, affectation_finale, observation)
                                    VALUES (%s, %s, %s, %s, %s, %s)
                                """, (date, matricule, shift, initiale, finale, obs))
                    
                    # Après enregistrement par Essalah, débloquer
                    cursor.execute("""
                        DELETE FROM affectations_bloques 
                        WHERE date = %s AND shift_id = %s
                    """, (date, shift))
                    
                    flash('Affectations finales enregistrées et débloquées!', 'success')
                else:
                    flash("Modification impossible après blocage - Seul Essalah peut modifier", 'danger')
            else:
                # Mode Fihri/Mourtazik - nouvelle insertion ou mise à jour
                for key in request.form:
                    if key.endswith('_initiale'):
                        matricule = key.replace('_initiale', '')
                        initiale = request.form.get(key, '').strip()
                        finale = request.form.get(f"{matricule}_finale", '').strip()
                        obs = request.form.get(f"{matricule}_obs", '').strip()
                        
                        # Vérifier si les champs sont remplis
                        if initiale or finale or obs:
                            cursor.execute("""
                                INSERT INTO affectationsjournalieres 
                                (date, employe_matricule, shift_id, affectation_initiale, affectation_finale, observation)
                                VALUES (%s, %s, %s, %s, %s, %s)
                                ON DUPLICATE KEY UPDATE 
                                    affectation_initiale = VALUES(affectation_initiale),
                                    affectation_finale = VALUES(affectation_finale),
                                    observation = VALUES(observation)
                            """, (date, matricule, shift, initiale, finale, obs))
                
                # Si c'est Fihri ou Mourtazik qui enregistre, bloquer le shift
                if current_user in ['J05079', 'J05042']:
                    cursor.execute("""
                        INSERT INTO affectations_bloques (date, shift_id, locked)
                        VALUES (%s, %s, 1)
                        ON DUPLICATE KEY UPDATE locked = 1
                    """, (date, shift))
                
                flash('Affectations enregistrées et bloquées pour validation!', 'success')
            
            connection.commit()
            
    except Exception as e:
        connection.rollback()
        flash(f"Erreur lors de l'enregistrement: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('essalah_interface', shift=shift, date=date))







@app.route('/calendrier-absences-mourtazik')
def calendrier_absences_mourtazik():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    # Vérification des autorisations
    if session['Matricule'] not in ['J05079', 'J05042', 'J05024']:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    # Récupération de l'année sélectionnée
    annee = request.args.get('annee', default=datetime.now().year, type=int)
    mois_selectionne = request.args.get('mois', default=datetime.now().month, type=int)
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupérer uniquement les employés de Mourtazik (groupe B)
            cursor.execute("""
                SELECT e.matricule, e.nom, e.prenom, e.fonction, g.nom as groupe_nom 
                FROM employes e
                JOIN groupes g ON e.groupe_id = g.id
                WHERE g.nom = 'B'
                ORDER BY e.nom, e.prenom
            """)
            employes = cursor.fetchall()
            
            # Récupérer les absences pour l'année sélectionnée (groupe B seulement)
            cursor.execute("""
                SELECT a.date, a.employe_matricule, a.affectation_finale
                FROM affectationsjournalieres a
                JOIN employes e ON a.employe_matricule = e.matricule
                JOIN groupes g ON e.groupe_id = g.id
                WHERE YEAR(a.date) = %s 
                AND g.nom = 'B'
                AND a.affectation_finale IN ('RH', 'CA', 'AT', 'F', 'M', 'CN', 'MAL', 'RC')
                ORDER BY a.date
            """, (annee,))
            absences = cursor.fetchall()
            
    finally:
        connection.close()
    
    types_absences = {
        'RH': 'Repos Hebdomadaire (RH)',
        'CA': 'Congé Administratif (CA)',
        'AT': 'Accident de Travail (AT)',
        'F': 'Formation (F)',
        'M': 'Mission (M)',
        'CN': 'Congé Naissance (CN)',
        'MAL': 'Maladie (MAL)',
        'RC': 'Repos Complémentaire (RC)'
    }
    
    calendrier_data = {}
    
    for emp in employes:
        calendrier_data[emp['matricule']] = {
            'nom': f"{emp['nom']} {emp['prenom']}",
            'fonction': emp['fonction'],
            'groupe': emp['groupe_nom'],
            'absences': {}
        }
    
    for absence in absences:
        matricule = absence['employe_matricule']
        date_str = absence['date'].strftime('%Y-%m-%d')
        code_absence = absence['affectation_finale']
        if matricule in calendrier_data and code_absence in types_absences:
            calendrier_data[matricule]['absences'][date_str] = types_absences[code_absence]
    
    employes_avec_repos = [e for e in employes if calendrier_data[e['matricule']]['absences']]
    
    mois_fr = [
        'Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin',
        'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'
    ]
    
    mois_liste = []
    for mois in range(1, 13):
        mois_date = datetime(int(annee), mois, 1)
        dernier_jour = (mois_date.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)
        mois_liste.append({
            'numero': mois,
            'nom': mois_fr[mois-1],
            'jours': dernier_jour.day,
            'selected': mois == mois_selectionne
        })
    
    now = datetime.now()
    annees_disponibles = list(range(now.year - 2, now.year + 3))
    
    return render_template('calendrier_absences_mourtazik.html',
                         annee=int(annee),
                         mois_selectionne=int(mois_selectionne),
                         mois_liste=mois_liste,
                         calendrier_data=calendrier_data,
                         employes=employes_avec_repos,
                         annees_disponibles=annees_disponibles)




@app.route('/enregistrer-repos', methods=['POST'])
def enregistrer_repos():
    if 'loggedin' not in session or session.get('Matricule') != 'J05042':
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('login'))

    matricule = request.form.get('matricule')
    date_repos = request.form.get('date_repos')
    type_repos = request.form.get('type_repos')
    shift_id = request.form.get('shift_id')
    observation = request.form.get('observation')

    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Vérifier si un repos existe déjà pour cette date et cet employé
            cursor.execute("""
                SELECT id FROM calendrier_repos 
                WHERE employe_matricule=%s AND date_repos=%s
            """, (matricule, date_repos))
            
            if cursor.fetchone():
                # Mise à jour
                cursor.execute("""
                    UPDATE calendrier_repos 
                    SET type_repos=%s, shift_id=%s, observation=%s
                    WHERE employe_matricule=%s AND date_repos=%s
                """, (type_repos, shift_id, observation, matricule, date_repos))
            else:
                # Insertion
                cursor.execute("""
                    INSERT INTO calendrier_repos 
                    (employe_matricule, date_repos, type_repos, shift_id, observation)
                    VALUES (%s, %s, %s, %s, %s)
                """, (matricule, date_repos, type_repos, shift_id, observation))
            
            connection.commit()
            flash('Repos enregistré avec succès!', 'success')
    except Exception as e:
        flash(f"Erreur: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('calendrier_repos_mourtazik', annee=datetime.strptime(date_repos, '%Y-%m-%d').year))

















@app.route('/programmation_repos', methods=['GET', 'POST'])
def programmation_repos():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    semaine_prochaine = datetime.date.today() + datetime.timedelta(days=7)
    dates_semaine = [semaine_prochaine + datetime.timedelta(days=i) for i in range(7)]
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupérer les employés du groupe B (Mourtazik)
            cursor.execute("""
                SELECT e.matricule, e.nom, e.prenom, g.nom as groupe_nom
                FROM employes e
                JOIN groupes g ON e.groupe_id = g.id
                WHERE e.groupe_id = 2
                ORDER BY e.nom, e.prenom
            """)
            employes = cursor.fetchall()
            
            # Récupérer les repos déjà programmés
            cursor.execute("""
                SELECT pr.employe_matricule, pr.date, pr.type_repos
                FROM programmation_repos pr
                JOIN employes e ON pr.employe_matricule = e.matricule
                WHERE e.groupe_id = 2
                AND pr.date BETWEEN %s AND %s
            """, (dates_semaine[0], dates_semaine[-1]))
            repos_existants = cursor.fetchall()
            
    except Exception as e:
        flash(f"Erreur lors de la récupération des données: {str(e)}", 'danger')
        return redirect(url_for('dashboard'))
    finally:
        connection.close()
    
    # Traitement du formulaire si c'est une soumission POST
    if request.method == 'POST' and session['Matricule'] == 'J05042':
        data = request.form.to_dict()
        connection = get_db_connection()
        try:
            with connection.cursor() as cursor:
                # Supprimer les anciennes entrées pour cette semaine
                cursor.execute("""
                    DELETE FROM programmation_repos
                    WHERE date BETWEEN %s AND %s
                    AND employe_matricule IN (
                        SELECT matricule FROM employes WHERE groupe_id = 2
                    )
                """, (dates_semaine[0], dates_semaine[-1]))
                
                # Insérer les nouvelles entrées
                for key, value in data.items():
                    if key.startswith('repos_'):
                        parts = key.split('_')
                        matricule = parts[1]
                        date_str = parts[2]
                        date_obj = datetime.datetime.strptime(date_str, '%Y-%m-%d').date()
                        
                        if value:  # Si un type de repos est sélectionné
                            cursor.execute("""
                                INSERT INTO programmation_repos
                                (employe_matricule, date, type_repos, programme_par)
                                VALUES (%s, %s, %s, %s)
                            """, (matricule, date_obj, value, session['Matricule']))
                
                connection.commit()
                flash('Programmation des repos enregistrée avec succès', 'success')
                
        except Exception as e:
            connection.rollback()
            flash(f"Erreur lors de l'enregistrement: {str(e)}", 'danger')
        finally:
            connection.close()
        
        return redirect(url_for('programmation_repos'))
    
    # Préparer les données pour l'affichage
    repos_par_employe = {}
    for emp in employes:
        repos_par_employe[emp['matricule']] = {
            'nom': f"{emp['nom']} {emp['prenom']}",
            'groupe': emp['groupe_nom'],
            'repos': {date: None for date in dates_semaine}
        }
    
    for repo in repos_existants:
        if repo['employe_matricule'] in repos_par_employe:
            repos_par_employe[repo['employe_matricule']]['repos'][repo['date']] = repo['type_repos']
    
    return render_template('programmation_repos.html',
                         employes=repos_par_employe,
                         dates_semaine=dates_semaine,
                         est_mourtazik=(session['Matricule'] == 'J05042'),
                         semaine_prochaine=semaine_prochaine)




# Route pour afficher la liste des employés de Mourtazik (Groupe B)
@app.route('/employes_mourtazik')
def employes_mourtazik():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    # Autoriser Essalah, Mourtazik et Fihri (les 3 chefs d'escale)
    authorized_users = ['J05024', 'J05042', 'J05079']
    if session['Matricule'] not in authorized_users:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            cursor.execute("""
                SELECT matricule, nom, prenom, fonction, groupe_id, 
                       est_sous_traitant, est_chef_escale 
                FROM employes 
                WHERE groupe_id = 2 
                ORDER BY nom, prenom
            """)
            employes = cursor.fetchall()
    except Exception as e:
        flash(f"Erreur lors de la récupération des employés: {str(e)}", 'danger')
        employes = []
    finally:
        connection.close()
    
    return render_template('employeMourtazik.html', employes=employes)

# Route pour ajouter un employé (Mourtazik)
@app.route('/add_employee_mourtazik', methods=['POST'])
def add_employee_mourtazik():
    if 'loggedin' not in session or session['Matricule'] not in ['J05024', 'J05042', 'J05079']:
        return redirect(url_for('login'))
    
    # Récupération des données du formulaire
    matricule = request.form['matricule']
    nom = request.form['nom']
    prenom = request.form['prenom']
    fonction = request.form['fonction']
    groupe_id = int(request.form['groupe_id'])
    est_sous_traitant = 1 if 'est_sous_traitant' in request.form else 0
    est_chef_escale = 1 if 'est_chef_escale' in request.form else 0
    
    # Validation des données
    if not matricule or not nom or not prenom or not fonction:
        flash('Tous les champs obligatoires doivent être remplis', 'danger')
        return redirect(url_for('employes_mourtazik'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Vérifier si le matricule existe déjà
            cursor.execute("SELECT 1 FROM employes WHERE matricule = %s", (matricule,))
            if cursor.fetchone():
                flash('Ce matricule existe déjà', 'danger')
                return redirect(url_for('employes_mourtazik'))
            
            # Insertion du nouvel employé
            cursor.execute("""
                INSERT INTO employes 
                (matricule, nom, prenom, fonction, groupe_id, est_sous_traitant, est_chef_escale)
                VALUES (%s, %s, %s, %s, %s, %s, %s)
            """, (matricule, nom, prenom, fonction, groupe_id, est_sous_traitant, est_chef_escale))
            
            # Si c'est un chef d'escale, mettre à jour la table groupes
            if est_chef_escale:
                cursor.execute("""
                    UPDATE groupes 
                    SET chef_escale_matricule = %s 
                    WHERE id = %s
                """, (matricule, groupe_id))
            
            connection.commit()
            flash('Employé ajouté avec succès', 'success')
            
    except Exception as e:
        connection.rollback()
        flash(f"Erreur lors de l'ajout de l'employé: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('employes_mourtazik'))

# Route pour modifier un employé (Mourtazik)
@app.route('/update_employee_mourtazik', methods=['POST'])
def update_employee_mourtazik():
    if 'loggedin' not in session or session['Matricule'] not in ['J05024', 'J05042', 'J05079']:
        return redirect(url_for('login'))
    
    # Récupération des données du formulaire
    matricule = request.form['matricule']
    nom = request.form['nom']
    prenom = request.form['prenom']
    fonction = request.form['fonction']
    groupe_id = int(request.form['groupe_id'])
    est_sous_traitant = 1 if 'est_sous_traitant' in request.form else 0
    est_chef_escale = 1 if 'est_chef_escale' in request.form else 0
    
    # Validation des données
    if not matricule or not nom or not prenom or not fonction:
        flash('Tous les champs obligatoires doivent être remplis', 'danger')
        return redirect(url_for('employes_mourtazik'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # 1. Récupérer les informations actuelles de l'employé
            cursor.execute("SELECT groupe_id, est_chef_escale FROM employes WHERE matricule = %s", (matricule,))
            current_data = cursor.fetchone()
            
            if not current_data:
                flash("L'employé n'existe pas", 'danger')
                return redirect(url_for('employes_mourtazik'))
            
            current_groupe = current_data['groupe_id']
            current_chef_status = current_data['est_chef_escale']
            
            # 2. Si l'employé devient chef d'escale ou change de groupe
            if est_chef_escale:
                # Vérifier s'il y a déjà un chef d'escale dans ce groupe
                cursor.execute("""
                    SELECT matricule FROM employes 
                    WHERE groupe_id = %s AND est_chef_escale = 1 AND matricule != %s
                """, (groupe_id, matricule))
                existing_chef = cursor.fetchone()
                
                if existing_chef:
                    # Retirer le statut de chef à l'ancien chef
                    cursor.execute("""
                        UPDATE employes SET est_chef_escale = 0 
                        WHERE matricule = %s
                    """, (existing_chef['matricule'],))
                
                # Mettre à jour la table groupes
                cursor.execute("""
                    UPDATE groupes 
                    SET chef_escale_matricule = %s 
                    WHERE id = %s
                """, (matricule, groupe_id))
            
            # 3. Si l'employé n'est plus chef d'escale mais l'était avant
            elif current_chef_status and not est_chef_escale:
                # Trouver un nouveau chef dans le même groupe
                cursor.execute("""
                    SELECT matricule FROM employes 
                    WHERE groupe_id = %s AND matricule != %s 
                    LIMIT 1
                """, (groupe_id, matricule))
                new_chef = cursor.fetchone()
                
                if new_chef:
                    # Désigner le nouveau chef
                    cursor.execute("""
                        UPDATE employes SET est_chef_escale = 1 
                        WHERE matricule = %s
                    """, (new_chef['matricule'],))
                    
                    # Mettre à jour la table groupes
                    cursor.execute("""
                        UPDATE groupes 
                        SET chef_escale_matricule = %s 
                        WHERE id = %s
                    """, (new_chef['matricule'], groupe_id))
                else:
                    flash("Attention: Aucun remplaçant comme chef d'escale dans ce groupe", 'warning')

            # 4. Mise à jour des informations de l'employé
            cursor.execute("""
                UPDATE employes 
                SET nom = %s, prenom = %s, fonction = %s, groupe_id = %s,
                    est_sous_traitant = %s, est_chef_escale = %s
                WHERE matricule = %s
            """, (nom, prenom, fonction, groupe_id, est_sous_traitant, est_chef_escale, matricule))
            
            connection.commit()
            flash('Employé mis à jour avec succès', 'success')
            
    except Exception as e:
        connection.rollback()
        flash(f"Erreur lors de la mise à jour de l'employé: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('employes_mourtazik'))

# Route pour supprimer un employé (Mourtazik)
@app.route('/delete_employee_mourtazik/<matricule>', methods=['GET'])
def delete_employee_mourtazik(matricule):
    if 'loggedin' not in session or session['Matricule'] not in ['J05024', 'J05042', 'J05079']:
        return redirect(url_for('login'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # 1. Vérifier si l'employé existe
            cursor.execute("SELECT * FROM employes WHERE matricule = %s", (matricule,))
            employee = cursor.fetchone()
            
            if not employee:
                flash("L'employé n'existe pas", 'danger')
                return redirect(url_for('employes_mourtazik'))

            # 2. Gestion spéciale pour les chefs d'escale
            if employee['est_chef_escale']:
                # Trouver un remplaçant dans le même groupe
                cursor.execute("""
                    SELECT matricule FROM employes 
                    WHERE groupe_id = %s AND matricule != %s 
                    LIMIT 1
                """, (employee['groupe_id'], matricule))
                replacement = cursor.fetchone()
                
                if replacement:
                    # Mettre à jour la table groupes
                    cursor.execute("""
                        UPDATE groupes 
                        SET chef_escale_matricule = %s 
                        WHERE id = %s
                    """, (replacement['matricule'], employee['groupe_id']))
                    
                    # Mettre à jour le nouveau chef d'escale
                    cursor.execute("""
                        UPDATE employes 
                        SET est_chef_escale = 1 
                        WHERE matricule = %s
                    """, (replacement['matricule'],))
                else:
                    flash("Impossible de supprimer: aucun remplaçant disponible comme chef d'escale", 'danger')
                    return redirect(url_for('employes_mourtazik'))

            # 3. Désactiver les contraintes de clé étrangère temporairement
            cursor.execute("SET FOREIGN_KEY_CHECKS = 0")
            
            # 4. Supprimer les références dans les autres tables
            cursor.execute("DELETE FROM affectationsjournalieres WHERE employe_matricule = %s", (matricule,))
            cursor.execute("DELETE FROM calendrier_repos WHERE employe_matricule = %s", (matricule,))
            
            # 5. Supprimer l'employé
            cursor.execute("DELETE FROM employes WHERE matricule = %s", (matricule,))
            
            # 6. Réactiver les contraintes
            cursor.execute("SET FOREIGN_KEY_CHECKS = 1")
            
            connection.commit()
            flash('Employé supprimé avec succès', 'success')
            
    except pymysql.Error as e:
        connection.rollback()
        flash(f"Erreur de base de données: {str(e)}", 'danger')
    except Exception as e:
        connection.rollback()
        flash(f"Erreur inattendue: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('employes_mourtazik'))








# Route pour afficher la liste des employés de Fihri (Groupe C)
@app.route('/employes_fihri')
def employes_fihri():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    # Autoriser Essalah, Mourtazik et Fihri (les 3 chefs d'escale)
    authorized_users = ['J05024', 'J05042', 'J05079']  # Matricules des chefs d'escale
    if session['Matricule'] not in authorized_users:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    # Connexion à la base
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupérer les employés du groupe C (Fihri)
            cursor.execute("""
                SELECT matricule, nom, prenom, fonction, groupe_id, 
                       est_sous_traitant, est_chef_escale 
                FROM employes 
                WHERE groupe_id = 3 
                ORDER BY nom, prenom
            """)
            employes = cursor.fetchall()
            
    except Exception as e:
        flash(f"Erreur lors de la récupération des employés: {str(e)}", 'danger')
        employes = []
    finally:
        connection.close()
    
    return render_template('employeFihri.html', employes=employes)

# Route pour ajouter un employé (Fihri)
@app.route('/add_employee_fihri', methods=['POST'])
def add_employee_fihri():
    if 'loggedin' not in session or session['Matricule'] not in ['J05024', 'J05042', 'J05079']:
        return redirect(url_for('login'))
    
    # Récupération des données du formulaire
    matricule = request.form['matricule']
    nom = request.form['nom']
    prenom = request.form['prenom']
    fonction = request.form['fonction']
    groupe_id = int(request.form['groupe_id'])
    est_sous_traitant = 1 if 'est_sous_traitant' in request.form else 0
    est_chef_escale = 1 if 'est_chef_escale' in request.form else 0
    
    # Validation des données
    if not matricule or not nom or not prenom or not fonction:
        flash('Tous les champs obligatoires doivent être remplis', 'danger')
        return redirect(url_for('employes_fihri'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Vérifier si le matricule existe déjà
            cursor.execute("SELECT 1 FROM employes WHERE matricule = %s", (matricule,))
            if cursor.fetchone():
                flash('Ce matricule existe déjà', 'danger')
                return redirect(url_for('employes_fihri'))
            
            # Insertion du nouvel employé
            cursor.execute("""
                INSERT INTO employes 
                (matricule, nom, prenom, fonction, groupe_id, est_sous_traitant, est_chef_escale)
                VALUES (%s, %s, %s, %s, %s, %s, %s)
            """, (matricule, nom, prenom, fonction, groupe_id, est_sous_traitant, est_chef_escale))
            
            connection.commit()
            flash('Employé ajouté avec succès', 'success')
            
    except Exception as e:
        connection.rollback()
        flash(f"Erreur lors de l'ajout de l'employé: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('employes_fihri'))

# Route pour modifier un employé (Fihri)
@app.route('/update_employee_fihri', methods=['POST'])
def update_employee_fihri():
    if 'loggedin' not in session or session['Matricule'] not in ['J05024', 'J05042', 'J05079']:
        return redirect(url_for('login'))
    
    # Récupération des données du formulaire
    matricule = request.form['matricule']
    nom = request.form['nom']
    prenom = request.form['prenom']
    fonction = request.form['fonction']
    groupe_id = int(request.form['groupe_id'])
    est_sous_traitant = 1 if 'est_sous_traitant' in request.form else 0
    est_chef_escale = 1 if 'est_chef_escale' in request.form else 0
    
    # Validation des données
    if not matricule or not nom or not prenom or not fonction:
        flash('Tous les champs obligatoires doivent être remplis', 'danger')
        return redirect(url_for('employes_fihri'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # 1. Récupérer les informations actuelles de l'employé
            cursor.execute("SELECT groupe_id, est_chef_escale FROM employes WHERE matricule = %s", (matricule,))
            current_data = cursor.fetchone()
            
            if not current_data:
                flash("L'employé n'existe pas", 'danger')
                return redirect(url_for('employes_fihri'))
            
            current_groupe = current_data['groupe_id']
            current_chef_status = current_data['est_chef_escale']
            
            # 2. Si l'employé devient chef d'escale ou change de groupe
            if est_chef_escale:
                # Vérifier s'il y a déjà un chef d'escale dans ce groupe
                cursor.execute("""
                    SELECT matricule FROM employes 
                    WHERE groupe_id = %s AND est_chef_escale = 1 AND matricule != %s
                """, (groupe_id, matricule))
                existing_chef = cursor.fetchone()
                
                if existing_chef:
                    # Retirer le statut de chef à l'ancien chef
                    cursor.execute("""
                        UPDATE employes SET est_chef_escale = 0 
                        WHERE matricule = %s
                    """, (existing_chef['matricule'],))
                
                # Mettre à jour la table groupes
                cursor.execute("""
                    UPDATE groupes 
                    SET chef_escale_matricule = %s 
                    WHERE id = %s
                """, (matricule, groupe_id))
            
            # 3. Si l'employé n'est plus chef d'escale mais l'était avant
            elif current_chef_status and not est_chef_escale:
                # Trouver un nouveau chef dans le même groupe
                cursor.execute("""
                    SELECT matricule FROM employes 
                    WHERE groupe_id = %s AND matricule != %s 
                    LIMIT 1
                """, (groupe_id, matricule))
                new_chef = cursor.fetchone()
                
                if new_chef:
                    # Désigner le nouveau chef
                    cursor.execute("""
                        UPDATE employes SET est_chef_escale = 1 
                        WHERE matricule = %s
                    """, (new_chef['matricule'],))
                    
                    # Mettre à jour la table groupes
                    cursor.execute("""
                        UPDATE groupes 
                        SET chef_escale_matricule = %s 
                        WHERE id = %s
                    """, (new_chef['matricule'], groupe_id))
                else:
                    flash("Attention: Aucun remplaçant comme chef d'escale dans ce groupe", 'warning')

            # 4. Mise à jour des informations de l'employé
            cursor.execute("""
                UPDATE employes 
                SET nom = %s, prenom = %s, fonction = %s, groupe_id = %s,
                    est_sous_traitant = %s, est_chef_escale = %s
                WHERE matricule = %s
            """, (nom, prenom, fonction, groupe_id, est_sous_traitant, est_chef_escale, matricule))
            
            connection.commit()
            flash('Employé mis à jour avec succès', 'success')
            
    except Exception as e:
        connection.rollback()
        flash(f"Erreur lors de la mise à jour de l'employé: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('employes_fihri'))

# Route pour supprimer un employé (Fihri)
@app.route('/delete_employee_fihri/<matricule>', methods=['GET'])
def delete_employee_fihri(matricule):
    if 'loggedin' not in session or session['Matricule'] not in ['J05024', 'J05042', 'J05079']:
        return redirect(url_for('login'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # 1. Vérifier si l'employé existe
            cursor.execute("SELECT * FROM employes WHERE matricule = %s", (matricule,))
            employee = cursor.fetchone()
            
            if not employee:
                flash("L'employé n'existe pas", 'danger')
                return redirect(url_for('employes_fihri'))

            # 2. Gestion spéciale pour les chefs d'escale
            if employee['est_chef_escale']:
                # Trouver un remplaçant dans le même groupe
                cursor.execute("""
                    SELECT matricule FROM employes 
                    WHERE groupe_id = %s AND matricule != %s 
                    LIMIT 1
                """, (employee['groupe_id'], matricule))
                replacement = cursor.fetchone()
                
                if replacement:
                    # Mettre à jour la table groupes
                    cursor.execute("""
                        UPDATE groupes 
                        SET chef_escale_matricule = %s 
                        WHERE id = %s
                    """, (replacement['matricule'], employee['groupe_id']))
                    
                    # Mettre à jour le nouveau chef d'escale
                    cursor.execute("""
                        UPDATE employes 
                        SET est_chef_escale = 1 
                        WHERE matricule = %s
                    """, (replacement['matricule'],))
                else:
                    flash("Impossible de supprimer: aucun remplaçant disponible comme chef d'escale", 'danger')
                    return redirect(url_for('employes_fihri'))

            # 3. Désactiver les contraintes de clé étrangère temporairement
            cursor.execute("SET FOREIGN_KEY_CHECKS = 0")
            
            # 4. Supprimer les références dans les autres tables
            cursor.execute("DELETE FROM affectationsjournalieres WHERE employe_matricule = %s", (matricule,))
            cursor.execute("DELETE FROM calendrier_repos WHERE employe_matricule = %s", (matricule,))
            
            # 5. Supprimer l'employé
            cursor.execute("DELETE FROM employes WHERE matricule = %s", (matricule,))
            
            # 6. Réactiver les contraintes
            cursor.execute("SET FOREIGN_KEY_CHECKS = 1")
            
            connection.commit()
            flash('Employé supprimé avec succès', 'success')
            
    except pymysql.Error as e:
        connection.rollback()
        flash(f"Erreur de base de données: {str(e)}", 'danger')
    except Exception as e:
        connection.rollback()
        flash(f"Erreur inattendue: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('employes_fihri'))







# Route pour afficher la liste des employés d'Essalah (Groupe A)
@app.route('/employes_essalah')
def employes_essalah():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    # Autoriser Essalah, Mourtazik et Fihri (les 3 chefs d'escale)
    authorized_users = ['J05024', 'J05042', 'J05079']
    if session['Matricule'] not in authorized_users:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            cursor.execute("""
                SELECT matricule, nom, prenom, fonction, groupe_id, 
                       est_sous_traitant, est_chef_escale 
                FROM employes 
                WHERE groupe_id = 1 
                ORDER BY nom, prenom
            """)
            employes = cursor.fetchall()
    except Exception as e:
        flash(f"Erreur lors de la récupération des employés: {str(e)}", 'danger')
        employes = []
    finally:
        connection.close()
    
    return render_template('employeEssalah.html', employes=employes)

# Route pour ajouter un employé (Essalah)
@app.route('/add_employee_essalah', methods=['POST'])
def add_employee_essalah():
    if 'loggedin' not in session or session['Matricule'] not in ['J05024', 'J05042', 'J05079']:
        return redirect(url_for('login'))
    
    # Récupération des données du formulaire
    matricule = request.form['matricule']
    nom = request.form['nom']
    prenom = request.form['prenom']
    fonction = request.form['fonction']
    groupe_id = int(request.form['groupe_id'])
    est_sous_traitant = 1 if 'est_sous_traitant' in request.form else 0
    est_chef_escale = 1 if 'est_chef_escale' in request.form else 0
    
    # Validation des données
    if not matricule or not nom or not prenom or not fonction:
        flash('Tous les champs obligatoires doivent être remplis', 'danger')
        return redirect(url_for('employes_essalah'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Vérifier si le matricule existe déjà
            cursor.execute("SELECT 1 FROM employes WHERE matricule = %s", (matricule,))
            if cursor.fetchone():
                flash('Ce matricule existe déjà', 'danger')
                return redirect(url_for('employes_essalah'))
            
            # Insertion du nouvel employé
            cursor.execute("""
                INSERT INTO employes 
                (matricule, nom, prenom, fonction, groupe_id, est_sous_traitant, est_chef_escale)
                VALUES (%s, %s, %s, %s, %s, %s, %s)
            """, (matricule, nom, prenom, fonction, groupe_id, est_sous_traitant, est_chef_escale))
            
            # Si c'est un chef d'escale, mettre à jour la table groupes
            if est_chef_escale:
                cursor.execute("""
                    UPDATE groupes 
                    SET chef_escale_matricule = %s 
                    WHERE id = %s
                """, (matricule, groupe_id))
            
            connection.commit()
            flash('Employé ajouté avec succès', 'success')
            
    except Exception as e:
        connection.rollback()
        flash(f"Erreur lors de l'ajout de l'employé: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('employes_essalah'))

# Route pour modifier un employé (Essalah)
@app.route('/update_employee_essalah', methods=['POST'])
def update_employee_essalah():
    if 'loggedin' not in session or session['Matricule'] not in ['J05024', 'J05042', 'J05079']:
        return redirect(url_for('login'))
    
    # Récupération des données du formulaire
    matricule = request.form['matricule']
    nom = request.form['nom']
    prenom = request.form['prenom']
    fonction = request.form['fonction']
    groupe_id = int(request.form['groupe_id'])
    est_sous_traitant = 1 if 'est_sous_traitant' in request.form else 0
    est_chef_escale = 1 if 'est_chef_escale' in request.form else 0
    
    # Validation des données
    if not matricule or not nom or not prenom or not fonction:
        flash('Tous les champs obligatoires doivent être remplis', 'danger')
        return redirect(url_for('employes_essalah'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # 1. Récupérer les informations actuelles de l'employé
            cursor.execute("SELECT groupe_id, est_chef_escale FROM employes WHERE matricule = %s", (matricule,))
            current_data = cursor.fetchone()
            
            if not current_data:
                flash("L'employé n'existe pas", 'danger')
                return redirect(url_for('employes_essalah'))
            
            current_groupe = current_data['groupe_id']
            current_chef_status = current_data['est_chef_escale']
            
            # 2. Si l'employé devient chef d'escale ou change de groupe
            if est_chef_escale:
                # Vérifier s'il y a déjà un chef d'escale dans ce groupe
                cursor.execute("""
                    SELECT matricule FROM employes 
                    WHERE groupe_id = %s AND est_chef_escale = 1 AND matricule != %s
                """, (groupe_id, matricule))
                existing_chef = cursor.fetchone()
                
                if existing_chef:
                    # Retirer le statut de chef à l'ancien chef
                    cursor.execute("""
                        UPDATE employes SET est_chef_escale = 0 
                        WHERE matricule = %s
                    """, (existing_chef['matricule'],))
                
                # Mettre à jour la table groupes
                cursor.execute("""
                    UPDATE groupes 
                    SET chef_escale_matricule = %s 
                    WHERE id = %s
                """, (matricule, groupe_id))
            
            # 3. Si l'employé n'est plus chef d'escale mais l'était avant
            elif current_chef_status and not est_chef_escale:
                # Trouver un nouveau chef dans le même groupe
                cursor.execute("""
                    SELECT matricule FROM employes 
                    WHERE groupe_id = %s AND matricule != %s 
                    LIMIT 1
                """, (groupe_id, matricule))
                new_chef = cursor.fetchone()
                
                if new_chef:
                    # Désigner le nouveau chef
                    cursor.execute("""
                        UPDATE employes SET est_chef_escale = 1 
                        WHERE matricule = %s
                    """, (new_chef['matricule'],))
                    
                    # Mettre à jour la table groupes
                    cursor.execute("""
                        UPDATE groupes 
                        SET chef_escale_matricule = %s 
                        WHERE id = %s
                    """, (new_chef['matricule'], groupe_id))
                else:
                    flash("Attention: Aucun remplaçant comme chef d'escale dans ce groupe", 'warning')

            # 4. Mise à jour des informations de l'employé
            cursor.execute("""
                UPDATE employes 
                SET nom = %s, prenom = %s, fonction = %s, groupe_id = %s,
                    est_sous_traitant = %s, est_chef_escale = %s
                WHERE matricule = %s
            """, (nom, prenom, fonction, groupe_id, est_sous_traitant, est_chef_escale, matricule))
            
            connection.commit()
            flash('Employé mis à jour avec succès', 'success')
            
    except Exception as e:
        connection.rollback()
        flash(f"Erreur lors de la mise à jour de l'employé: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('employes_essalah'))

# Route pour supprimer un employé (Essalah)
@app.route('/delete_employee_essalah/<matricule>', methods=['GET'])
def delete_employee_essalah(matricule):
    if 'loggedin' not in session or session['Matricule'] not in ['J05024', 'J05042', 'J05079']:
        return redirect(url_for('login'))
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # 1. Vérifier si l'employé existe
            cursor.execute("SELECT * FROM employes WHERE matricule = %s", (matricule,))
            employee = cursor.fetchone()
            
            if not employee:
                flash("L'employé n'existe pas", 'danger')
                return redirect(url_for('employes_essalah'))

            # 2. Gestion spéciale pour les chefs d'escale
            if employee['est_chef_escale']:
                # Trouver un remplaçant dans le même groupe
                cursor.execute("""
                    SELECT matricule FROM employes 
                    WHERE groupe_id = %s AND matricule != %s 
                    LIMIT 1
                """, (employee['groupe_id'], matricule))
                replacement = cursor.fetchone()
                
                if replacement:
                    # Mettre à jour la table groupes
                    cursor.execute("""
                        UPDATE groupes 
                        SET chef_escale_matricule = %s 
                        WHERE id = %s
                    """, (replacement['matricule'], employee['groupe_id']))
                    
                    # Mettre à jour le nouveau chef d'escale
                    cursor.execute("""
                        UPDATE employes 
                        SET est_chef_escale = 1 
                        WHERE matricule = %s
                    """, (replacement['matricule'],))
                else:
                    flash("Impossible de supprimer: aucun remplaçant disponible comme chef d'escale", 'danger')
                    return redirect(url_for('employes_essalah'))

            # 3. Désactiver les contraintes de clé étrangère temporairement
            cursor.execute("SET FOREIGN_KEY_CHECKS = 0")
            
            # 4. Supprimer les références dans les autres tables
            cursor.execute("DELETE FROM affectationsjournalieres WHERE employe_matricule = %s", (matricule,))
            cursor.execute("DELETE FROM calendrier_repos WHERE employe_matricule = %s", (matricule,))
            
            # 5. Supprimer l'employé
            cursor.execute("DELETE FROM employes WHERE matricule = %s", (matricule,))
            
            # 6. Réactiver les contraintes
            cursor.execute("SET FOREIGN_KEY_CHECKS = 1")
            
            connection.commit()
            flash('Employé supprimé avec succès', 'success')
            
    except pymysql.Error as e:
        connection.rollback()
        flash(f"Erreur de base de données: {str(e)}", 'danger')
    except Exception as e:
        connection.rollback()
        flash(f"Erreur inattendue: {str(e)}", 'danger')
    finally:
        connection.close()
    
    return redirect(url_for('employes_essalah'))



@app.route('/rechercher-employe-mourtazik', methods=['GET'])
def rechercher_employe_mourtazik():
    if 'loggedin' not in session:
        return jsonify({'error': 'Non autorisé'}), 401
    
    search_term = request.args.get('q', '').lower()
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Rechercher les employés du groupe B (Mourtazik)
            cursor.execute("""
                SELECT e.matricule, e.nom, e.prenom, e.fonction 
                FROM employes e
                JOIN groupes g ON e.groupe_id = g.id
                WHERE g.nom = 'B' 
                AND (LOWER(e.nom) LIKE %s OR LOWER(e.prenom) LIKE %s OR LOWER(e.matricule) LIKE %s)
                ORDER BY e.nom, e.prenom
            """, (f'%{search_term}%', f'%{search_term}%', f'%{search_term}%'))
            
            employes = cursor.fetchall()
            
            # Pour chaque employé, compter le nombre total d'absences
            results = []
            for emp in employes:
                cursor.execute("""
                    SELECT COUNT(*) as total 
                    FROM affectationsjournalieres 
                    WHERE employe_matricule = %s 
                    AND affectation_finale IN ('RH', 'CA', 'AT', 'F', 'M', 'CN', 'MAL', 'RC')
                """, (emp['matricule'],))
                count = cursor.fetchone()['total']
                
                results.append({
                    'matricule': emp['matricule'],
                    'nom': emp['nom'],
                    'prenom': emp['prenom'],
                    'fonction': emp['fonction'],
                    'total_absences': count
                })
            
            return jsonify(results)
    finally:
        connection.close()






@app.route('/rechercher-employe-essalah', methods=['GET'])
def rechercher_employe_essalah():
    if 'loggedin' not in session:
        return jsonify({'error': 'Non autorisé'}), 401
    
    search_term = request.args.get('q', '').lower()
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Rechercher les employés du groupe A (Essalah)
            cursor.execute("""
                SELECT e.matricule, e.nom, e.prenom, e.fonction 
                FROM employes e
                JOIN groupes g ON e.groupe_id = g.id
                WHERE g.nom = 'A' 
                AND (LOWER(e.nom) LIKE %s OR LOWER(e.prenom) LIKE %s OR LOWER(e.matricule) LIKE %s)
                ORDER BY e.nom, e.prenom
            """, (f'%{search_term}%', f'%{search_term}%', f'%{search_term}%'))
            
            employes = cursor.fetchall()
            
            # Pour chaque employé, compter le nombre total d'absences
            results = []
            for emp in employes:
                cursor.execute("""
                    SELECT COUNT(*) as total 
                    FROM affectationsjournalieres 
                    WHERE employe_matricule = %s 
                    AND affectation_finale IN ('RH', 'CA', 'AT', 'F', 'M', 'CN', 'MAL', 'RC')
                """, (emp['matricule'],))
                count = cursor.fetchone()['total']
                
                results.append({
                    'matricule': emp['matricule'],
                    'nom': emp['nom'],
                    'prenom': emp['prenom'],
                    'fonction': emp['fonction'],
                    'total_absences': count
                })
            
            return jsonify(results)
    finally:
        connection.close()






@app.route('/rechercher-employe-fihri', methods=['GET'])
def rechercher_employe_fihri():
    if 'loggedin' not in session:
        return jsonify({'error': 'Non autorisé'}), 401
    
    search_term = request.args.get('q', '').lower()
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Rechercher les employés du groupe C (Fihri)
            cursor.execute("""
                SELECT e.matricule, e.nom, e.prenom, e.fonction 
                FROM employes e
                JOIN groupes g ON e.groupe_id = g.id
                WHERE g.nom = 'C' 
                AND (LOWER(e.nom) LIKE %s OR LOWER(e.prenom) LIKE %s OR LOWER(e.matricule) LIKE %s)
                ORDER BY e.nom, e.prenom
            """, (f'%{search_term}%', f'%{search_term}%', f'%{search_term}%'))
            
            employes = cursor.fetchall()
            
            # Pour chaque employé, compter le nombre total d'absences
            results = []
            for emp in employes:
                cursor.execute("""
                    SELECT COUNT(*) as total 
                    FROM affectationsjournalieres 
                    WHERE employe_matricule = %s 
                    AND affectation_finale IN ('RH', 'CA', 'AT', 'F', 'M', 'CN', 'MAL', 'RC')
                """, (emp['matricule'],))
                count = cursor.fetchone()['total']
                
                results.append({
                    'matricule': emp['matricule'],
                    'nom': emp['nom'],
                    'prenom': emp['prenom'],
                    'fonction': emp['fonction'],
                    'total_absences': count
                })
            
            return jsonify(results)
    finally:
        connection.close()















@app.route('/calendrier-absences-fihri')
def calendrier_absences_fihri():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    # Vérification des autorisations
    if session['Matricule'] not in ['J05079', 'J05042', 'J05024']:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    # Récupération de l'année sélectionnée
    annee = request.args.get('annee', default=datetime.now().year, type=int)
    mois_selectionne = request.args.get('mois', default=datetime.now().month, type=int)
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupérer uniquement les employés de Fihri (groupe C)
            cursor.execute("""
                SELECT e.matricule, e.nom, e.prenom, e.fonction, g.nom as groupe_nom 
                FROM employes e
                JOIN groupes g ON e.groupe_id = g.id
                WHERE g.nom = 'C'
                ORDER BY e.nom, e.prenom
            """)
            employes = cursor.fetchall()
            
            # Récupérer les absences pour l'année sélectionnée (groupe C seulement)
            cursor.execute("""
                SELECT a.date, a.employe_matricule, a.affectation_finale
                FROM affectationsjournalieres a
                JOIN employes e ON a.employe_matricule = e.matricule
                JOIN groupes g ON e.groupe_id = g.id
                WHERE YEAR(a.date) = %s 
                AND g.nom = 'C'
                AND a.affectation_finale IN ('RH', 'CA', 'AT', 'F', 'M', 'CN', 'MAL', 'RC')
                ORDER BY a.date
            """, (annee,))
            absences = cursor.fetchall()
            
    finally:
        connection.close()
    
    types_absences = {
        'RH': 'Repos Hebdomadaire (RH)',
        'CA': 'Congé Administratif (CA)',
        'AT': 'Accident de Travail (AT)',
        'F': 'Formation (F)',
        'M': 'Mission (M)',
        'CN': 'Congé Naissance (CN)',
        'MAL': 'Maladie (MAL)',
        'RC': 'Repos Complémentaire (RC)'
    }
    
    calendrier_data = {}
    
    for emp in employes:
        calendrier_data[emp['matricule']] = {
            'nom': f"{emp['nom']} {emp['prenom']}",
            'fonction': emp['fonction'],
            'groupe': emp['groupe_nom'],
            'absences': {}
        }
    
    for absence in absences:
        matricule = absence['employe_matricule']
        date_str = absence['date'].strftime('%Y-%m-%d')
        code_absence = absence['affectation_finale']
        if matricule in calendrier_data and code_absence in types_absences:
            calendrier_data[matricule]['absences'][date_str] = types_absences[code_absence]
    
    employes_avec_repos = [e for e in employes if calendrier_data[e['matricule']]['absences']]
    
    mois_fr = [
        'Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin',
        'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'
    ]
    
    mois_liste = []
    for mois in range(1, 13):
        mois_date = datetime(int(annee), mois, 1)
        dernier_jour = (mois_date.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)
        mois_liste.append({
            'numero': mois,
            'nom': mois_fr[mois-1],
            'jours': dernier_jour.day,
            'selected': mois == mois_selectionne
        })
    
    now = datetime.now()
    annees_disponibles = list(range(now.year - 2, now.year + 3))
    
    return render_template('calendrier_absences_fihri.html',
                         annee=int(annee),
                         mois_selectionne=int(mois_selectionne),
                         mois_liste=mois_liste,
                         calendrier_data=calendrier_data,
                         employes=employes_avec_repos,
                         annees_disponibles=annees_disponibles)








@app.route('/calendrier-absences-essalah')
def calendrier_absences_essalah():
    if 'loggedin' not in session:
        return redirect(url_for('login'))
    
    # Vérification des autorisations
    if session['Matricule'] not in ['J05024', 'J05042', 'J05079']:
        flash('Accès non autorisé', 'danger')
        return redirect(url_for('dashboard'))
    
    # Récupération de l'année sélectionnée
    annee = request.args.get('annee', default=datetime.now().year, type=int)
    mois_selectionne = request.args.get('mois', default=datetime.now().month, type=int)
    
    connection = get_db_connection()
    try:
        with connection.cursor() as cursor:
            # Récupérer uniquement les employés de Essalah (groupe A)
            cursor.execute("""
                SELECT e.matricule, e.nom, e.prenom, e.fonction, g.nom as groupe_nom 
                FROM employes e
                JOIN groupes g ON e.groupe_id = g.id
                WHERE g.nom = 'A'
                ORDER BY e.nom, e.prenom
            """)
            employes = cursor.fetchall()
            
            # Récupérer les absences pour l'année sélectionnée (groupe A seulement)
            cursor.execute("""
                SELECT a.date, a.employe_matricule, a.affectation_finale
                FROM affectationsjournalieres a
                JOIN employes e ON a.employe_matricule = e.matricule
                JOIN groupes g ON e.groupe_id = g.id
                WHERE YEAR(a.date) = %s 
                AND g.nom = 'A'
                AND a.affectation_finale IN ('RH', 'CA', 'AT', 'F', 'M', 'CN', 'MAL', 'RC')
                ORDER BY a.date
            """, (annee,))
            absences = cursor.fetchall()
            
    finally:
        connection.close()
    
    types_absences = {
        'RH': 'Repos Hebdomadaire (RH)',
        'CA': 'Congé Administratif (CA)',
        'AT': 'Accident de Travail (AT)',
        'F': 'Formation (F)',
        'M': 'Mission (M)',
        'CN': 'Congé Naissance (CN)',
        'MAL': 'Maladie (MAL)',
        'RC': 'Repos Complémentaire (RC)'
    }
    
    calendrier_data = {}
    
    for emp in employes:
        calendrier_data[emp['matricule']] = {
            'nom': f"{emp['nom']} {emp['prenom']}",
            'fonction': emp['fonction'],
            'groupe': emp['groupe_nom'],
            'absences': {}
        }
    
    for absence in absences:
        matricule = absence['employe_matricule']
        date_str = absence['date'].strftime('%Y-%m-%d')
        code_absence = absence['affectation_finale']
        if matricule in calendrier_data and code_absence in types_absences:
            calendrier_data[matricule]['absences'][date_str] = types_absences[code_absence]
    
    employes_avec_repos = [e for e in employes if calendrier_data[e['matricule']]['absences']]
    
    mois_fr = [
        'Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin',
        'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'
    ]
    
    mois_liste = []
    for mois in range(1, 13):
        mois_date = datetime(int(annee), mois, 1)
        dernier_jour = (mois_date.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)
        mois_liste.append({
            'numero': mois,
            'nom': mois_fr[mois-1],
            'jours': dernier_jour.day,
            'selected': mois == mois_selectionne
        })
    
    now = datetime.now()
    annees_disponibles = list(range(now.year - 2, now.year + 3))
    
    return render_template('calendrier_absences_essalah.html',
                         annee=int(annee),
                         mois_selectionne=int(mois_selectionne),
                         mois_liste=mois_liste,
                         calendrier_data=calendrier_data,
                         employes=employes_avec_repos,
                         annees_disponibles=annees_disponibles)




























if __name__ == '__main__':
    app.run(debug=True)




