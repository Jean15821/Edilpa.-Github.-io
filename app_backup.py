import os
import sqlite3
import datetime
import shutil
from flask import Flask, render_template_string, request, redirect, url_for, flash, send_file
from openpyxl import Workbook, load_workbook
from io import BytesIO

app = Flask(__name__)
app.secret_key = 'edilpa_secret'
DB_NAME = "edilpa.db"

def get_db():
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    return conn

HTML = """
<!DOCTYPE html>
<html>
<head><meta name="viewport" content="width=device-width, initial-scale=1"><title>EDILPA</title>
<style>
    body { font-family: sans-serif; background: #f4f6f9; margin: 0; padding: 20px; }
    .container { max-width: 600px; margin: auto; background: white; padding: 20px; border-radius: 10px; }
    .btn { display: inline-block; padding: 10px 15px; margin: 5px; background: #dcb635; color: white; text-decoration: none; border-radius: 5px; border: none; }
    .btn-sec { background: white; color: #333; border: 1px solid #ccc; }
    .btn-whatsapp { background: #25D366; color: white; padding: 5px 10px; font-size: 13px; border-radius: 20px; text-decoration: none; display: inline-block; }
    .btn-whatsapp-icone { background: #25D366; border: none; border-radius: 50%; width: 36px; height: 36px; font-size: 16px; cursor: pointer; }
    .btn-whatsapp-global { background: #25D366; color: white; padding: 10px 16px; border: none; border-radius: 8px; font-weight: bold; cursor: pointer; }
    .modal-whatsapp { position: fixed; inset: 0; background: rgba(0,0,0,.5); display: none; align-items: center; justify-content: center; z-index: 1000; }
    .modal-contenu { background: white; padding: 20px; border-radius: 10px; width: 90%; max-width: 400px; max-height: 80vh; overflow-y: auto; }
    .ligne-modal { display: flex; justify-content: space-between; align-items: center; padding: 8px 0; border-bottom: 1px solid #eee; }
    .ligne-modal button { background: #25D366; border: none; border-radius: 50%; width: 32px; height: 32px; }
    input { width: 100%; padding: 10px; margin-bottom: 10px; border: 1px solid #ddd; border-radius: 5px; box-sizing: border-box; }
    table { width: 100%; border-collapse: collapse; margin-top: 15px; }
    th { background: #1a2a47; color: white; padding: 8px; text-align: left; }
    td { padding: 8px; border-bottom: 1px solid #eee; vertical-align: middle; }
    .flash { padding: 10px; background: #d1ecf1; border-radius: 5px; margin-bottom: 10px; }
</style>
</head>
<body>
<div class="container">
    <h2>Gestion EDILPA</h2>
    {% with messages = get_flashed_messages() %}{% if messages %}<div class="flash">{{ messages[0] }}</div>{% endif %}{% endwith %}
    <form method="GET"><input type="text" name="search" placeholder="Rechercher..." value="{{ search }}"><button type="submit" class="btn" style="width:100%">Rechercher</button></form>
    <div style="margin:15px 0">
        <a href="/add" class="btn">+ Nouveau membre</a>
        <a href="/export_excel" class="btn btn-sec">Exporter Excel</a>
        <a href="/import_excel" class="btn btn-sec">Importer Excel</a>
        <a href="/rapports" class="btn btn-sec">Rapports</a>
        <a href="/backup" class="btn btn-sec">Sauvegarder</a>
        <button onclick="ouvrirModalWhatsApp()" class="btn-whatsapp-global">💬 Contacter (WhatsApp)</button>
    </div>

    <div id="modalWhatsApp" class="modal-whatsapp">
        <div class="modal-contenu">
            <h3>Contacter un membre</h3>
            <input type="text" id="rechercheModal" placeholder="Rechercher..." onkeyup="filtrerModal()">
            <div id="listeModal">
                {% for m in members %}
                {% if m['telephone'] %}
                <div class="ligne-modal" data-nom="{{ (m['nom']~' '~m['prenom'])|lower }}" data-tel="{{ m['telephone'] }}">
                    <span>{{ m['nom'] }} {{ m['prenom'] }}</span>
                    <button onclick="ouvrirWhatsApp('{{ m['telephone'] }}')">💬</button>
                </div>
                {% endif %}
                {% endfor %}
            </div>
            <button onclick="copierTousLesNumeros()" class="btn btn-sec" style="width:100%;margin-top:10px">📋 Copier tous les numéros</button>
            <button onclick="fermerModalWhatsApp()" class="btn" style="width:100%">Fermer</button>
        </div>
    </div>
    <p>{{ members|length }} membre(s)</p>
    <table>
        <tr><th>NOM</th><th>TÉL</th><th>MINISTÈRE</th><th>ACTION</th></tr>
        {% for m in members %}
        <tr>
            <td>{{ m['nom'] }}<br><small>{{ m['prenom'] }}</small></td>
            <td>{{ m['telephone'] }}</td>
            <td>{{ m['ministere'] }}</td>
            <td>
                {% if m['telephone'] %}
                <button onclick="ouvrirWhatsApp('{{ m['telephone'] }}')" class="btn-whatsapp-icone" title="WhatsApp">💬</button>
                {% endif %}
            </td>
        </tr>
        {% endfor %}
    </table>
</div>
<script>
function formaterNumero(numero) {
    let n = numero.replace(/\D/g, '');
    if (n.length === 8) n = '509' + n;
    return n;
}
function ouvrirWhatsApp(numero) {
    const tel = formaterNumero(numero);
    window.open('https://wa.me/' + tel + '?text=Bonjour%20membre%20EDILPA', '_blank');
}
function ouvrirModalWhatsApp() {
    document.getElementById('modalWhatsApp').style.display = 'flex';
}
function fermerModalWhatsApp() {
    document.getElementById('modalWhatsApp').style.display = 'none';
}
function filtrerModal() {
    const r = document.getElementById('rechercheModal').value.toLowerCase();
    document.querySelectorAll('.ligne-modal').forEach(l => {
        l.style.display = l.dataset.nom.includes(r) ? 'flex' : 'none';
    });
}
function copierTousLesNumeros() {
    const numeros = [...document.querySelectorAll('.ligne-modal')]
        .map(l => formaterNumero(l.dataset.tel)).join('\n');
    navigator.clipboard.writeText(numeros).then(() => alert('Numéros copiés — colle-les dans WhatsApp pour créer une liste de diffusion.'));
}
</script>
</body>
</html>
"""

@app.route('/')
def index():
    search = request.args.get('search', '')
    conn = get_db()
    cur = conn.execute("SELECT * FROM membres ORDER BY nom") if not search else conn.execute("SELECT * FROM membres WHERE nom LIKE ? OR telephone LIKE ?", (f'%{search}%', f'%{search}%'))
    members = cur.fetchall()
    conn.close()
    return render_template_string(HTML, members=members, search=search)

@app.route('/add', methods=['GET', 'POST'])
def add():
    if request.method == 'POST':
        conn = get_db()
        conn.execute("INSERT INTO membres (nom, prenom, telephone, email, ministere, statut, zone) VALUES (?, ?, ?, ?, ?, ?, ?)",
                     (request.form['nom'], request.form['prenom'], request.form['telephone'], request.form['email'], request.form['ministere'], 'Actif', request.form['zone']))
        conn.commit()
        conn.close()
        flash("Membre ajouté avec succès !")
        return redirect(url_for('index'))
    return '''<form method="POST">
        Nom: <input name="nom" required><br>Prénom: <input name="prenom"><br>Téléphone: <input name="telephone"><br>Email: <input name="email"><br>Ministère: <input name="ministere"><br>Zone: <input name="zone"><br>
        <button type="submit" class="btn">Enregistrer</button> <a href="/">Annuler</a>
    </form>'''

@app.route('/export_excel')
def export_excel():
    conn = get_db()
    rows = conn.execute("SELECT * FROM membres").fetchall()
    conn.close()
    wb = Workbook()
    ws = wb.active
    ws.append(["ID","Nom","Prénom","Téléphone","Email","Ministère","Statut","Zone"])
    for r in rows: ws.append([r['id'], r['nom'], r['prenom'], r['telephone'], r['email'], r['ministere'], r['statut'], r['zone']])
    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return send_file(out, download_name="membres_edilpa.xlsx", as_attachment=True)

@app.route('/import_excel', methods=['GET', 'POST'])
def import_excel():
    if request.method == 'POST':
        wb = load_workbook(request.files['file'])
        conn = get_db()
        for row in wb.active.iter_rows(min_row=2, values_only=True):
            if row[0] and row[2]:
                try: conn.execute("INSERT INTO membres (nom, prenom, telephone, ministere) VALUES (?, ?, ?, ?)", (row[0], row[1], row[2], row[3] or 'Membre'))
                except: pass
        conn.commit()
        conn.close()
        flash("Import terminé !")
        return redirect(url_for('index'))
    return '''<form method="POST" enctype="multipart/form-data"><input type="file" name="file"><button type="submit">Importer</button></form>'''

@app.route('/rapports')
def rapports():
    conn = get_db()
    total = conn.execute("SELECT COUNT(*) FROM membres").fetchone()[0]
    ministeres = conn.execute("SELECT ministere, COUNT(*) FROM membres GROUP BY ministere").fetchall()
    conn.close()
    return f"<h3>Tableau de bord</h3><p>Total: {total}</p><p>Ministères: {dict(ministeres)}</p><a href='/'>Retour</a>"

@app.route('/backup')
def backup():
    os.makedirs("backups", exist_ok=True)
    name = f"backups/edilpa_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.db"
    shutil.copyfile(DB_NAME, name)
    flash("Sauvegarde créée !")
    return redirect(url_for('index'))

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000)
