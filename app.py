import os
import time
import win32com.client
from flask import Flask, render_template, request, jsonify
from flask_cors import CORS
import threading
import pythoncom

app = Flask(__name__, 
            template_folder='templates',
            static_folder='static')
CORS(app)

# Status da conversão
status_conversao = {
    "em_andamento": False,
    "total": 0,
    "atual": 0,
    "sucesso": 0,
    "falhas": 0,
    "pulados": 0,
    "log": [],
    "concluido": False,
    "mensagem": "Aguardando"
}

contador_log = 0

def encontrar_excels(caminho_raiz):
    """Encontra todos os arquivos Excel"""
    arquivos = []
    if not os.path.exists(caminho_raiz):
        return arquivos
    
    for raiz, _, arquivos_lista in os.walk(caminho_raiz):
        for arq in arquivos_lista:
            if arq.lower().endswith(('.xlsx', '.xls')) and not arq.startswith('~'):
                arquivos.append(os.path.join(raiz, arq))
    return arquivos

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/selecionar_pasta')
def selecionar_pasta():
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes('-topmost', True)
        pasta = filedialog.askdirectory(title="Selecione a pasta RAIZ")
        root.destroy()
        if pasta:
            pasta = pasta.replace('/', '\\')
            return jsonify({"caminho": pasta})
    except:
        pass
    return jsonify({"caminho": None})

@app.route('/contar_arquivos', methods=['POST'])
def contar_arquivos():
    data = request.get_json()
    caminho = data.get('caminho')
    if caminho and os.path.exists(caminho):
        arquivos = encontrar_excels(caminho)
        return jsonify({"total": len(arquivos)})
    return jsonify({"total": 0})

@app.route('/iniciar_conversao', methods=['POST'])
def iniciar_conversao():
    global status_conversao, contador_log
    data = request.get_json()
    caminho = data.get('caminho')
    
    if status_conversao["em_andamento"]:
        return jsonify({"erro": "Conversão em andamento"}), 400
    
    if not caminho or not os.path.exists(caminho):
        return jsonify({"erro": "Caminho inválido"}), 400
    
    status_conversao = {
        "em_andamento": True,
        "total": 0,
        "atual": 0,
        "sucesso": 0,
        "falhas": 0,
        "pulados": 0,
        "log": [],
        "concluido": False,
        "mensagem": "Iniciando conversão..."
    }
    contador_log = 0
    
    thread = threading.Thread(target=executar_conversao, args=(caminho,))
    thread.daemon = True
    thread.start()
    
    return jsonify({"status": "iniciado"})

def executar_conversao(caminho_raiz):
    global status_conversao, contador_log
    
    pythoncom.CoInitialize()
    excel = None
    
    try:
        arquivos = encontrar_excels(caminho_raiz)
        status_conversao["total"] = len(arquivos)
        
        contador_log += 1
        status_conversao["log"].append({
            "id": contador_log,
            "mensagem": f"🔍 Encontrados {len(arquivos)} arquivos Excel",
            "tipo": "info"
        })
        
        if not arquivos:
            status_conversao["concluido"] = True
            status_conversao["em_andamento"] = False
            return
        
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        
        sucesso = 0
        falhas = 0
        inicio_total = time.time()
        
        for i, arquivo in enumerate(arquivos, 1):
            status_conversao["atual"] = i
            nome_arquivo = os.path.basename(arquivo)
            status_conversao["mensagem"] = f"Convertendo: {nome_arquivo} ({i}/{len(arquivos)})"
            
            pasta_destino = os.path.dirname(arquivo)
            nome_pdf = nome_arquivo.replace('.xlsx', '.pdf').replace('.xls', '.pdf')
            caminho_pdf = os.path.join(pasta_destino, nome_pdf)
            
            if os.path.exists(caminho_pdf):
                contador_log += 1
                status_conversao["log"].append({
                    "id": contador_log,
                    "mensagem": f"🔄 [{i}/{len(arquivos)}] Sobrescrevendo: {nome_arquivo}",
                    "tipo": "overwrite"
                })
            
            try:
                inicio = time.time()
                
                wb = excel.Workbooks.Open(arquivo, UpdateLinks=False, ReadOnly=True, IgnoreReadOnlyRecommended=True)
                ws = wb.Worksheets(1)
                ws.ExportAsFixedFormat(0, caminho_pdf)
                wb.Close(SaveChanges=False)
                
                tempo = time.time() - inicio
                sucesso += 1
                status_conversao["sucesso"] = sucesso
                
                contador_log += 1
                status_conversao["log"].append({
                    "id": contador_log,
                    "mensagem": f"✅ [{i}/{len(arquivos)}] {nome_arquivo} convertido em {tempo:.1f}s",
                    "tipo": "success"
                })
                
            except Exception as e:
                falhas += 1
                status_conversao["falhas"] = falhas
                contador_log += 1
                status_conversao["log"].append({
                    "id": contador_log,
                    "mensagem": f"❌ [{i}/{len(arquivos)}] Erro: {nome_arquivo[:40]} - {str(e)[:50]}",
                    "tipo": "error"
                })
        
        tempo_total = time.time() - inicio_total
        status_conversao["mensagem"] = f"Concluído! {sucesso} convertidos em {tempo_total:.1f}s"
        
        contador_log += 1
        status_conversao["log"].append({
            "id": contador_log,
            "mensagem": f"📊 FINAL: {sucesso} convertidos, {falhas} falhas - Tempo: {tempo_total:.1f}s",
            "tipo": "info"
        })
        
    except Exception as e:
        status_conversao["mensagem"] = f"Erro geral: {str(e)}"
        contador_log += 1
        status_conversao["log"].append({
            "id": contador_log,
            "mensagem": f"💥 ERRO GERAL: {str(e)}",
            "tipo": "error"
        })
    
    finally:
        if excel:
            try:
                excel.Quit()
                del excel
            except:
                pass
        status_conversao["em_andamento"] = False
        status_conversao["concluido"] = True
        pythoncom.CoUninitialize()

@app.route('/status')
def status():
    global status_conversao
    ultimo_log = status_conversao.get("log", [])[-1] if status_conversao.get("log") else None
    return jsonify({
        "em_andamento": status_conversao.get("em_andamento", False),
        "total": status_conversao.get("total", 0),
        "atual": status_conversao.get("atual", 0),
        "sucesso": status_conversao.get("sucesso", 0),
        "falhas": status_conversao.get("falhas", 0),
        "pulados": status_conversao.get("pulados", 0),
        "mensagem": status_conversao.get("mensagem", ""),
        "concluido": status_conversao.get("concluido", False),
        "ultimo_log": ultimo_log
    })

if __name__ == '__main__':
    print("=" * 60)
    print(" CONVERSOR ROMANEIO - SOBRESCREVE PDFs EXISTENTES")
    print("=" * 60)
    print("📍 Acesse: http://localhost:5000")
    import socket
    try:
        ip = socket.gethostbyname(socket.gethostname())
        print(f"🌐 Rede: http://{ip}:5000")
    except:
        pass
    print("=" * 60)
    print("⚠️  ATENÇÃO: PDFs existentes serão SOBRESCRITOS!")
    print("=" * 60)
    
    app.run(host='0.0.0.0', port=5000, debug=True, use_reloader=False)