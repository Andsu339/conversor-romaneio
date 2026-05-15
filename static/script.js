let conversaoAtiva = false;
let ultimoLogId = 0;

function adicionarLog(mensagem, tipo) {
    const logDiv = document.getElementById('logArea');
    const entry = document.createElement('div');
    entry.className = `log-entry log-${tipo}`;
    const hora = new Date().toLocaleTimeString('pt-BR');
    entry.innerHTML = `[${hora}] ${mensagem}`;
    logDiv.appendChild(entry);
    entry.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    
    // Limitar logs (manter últimos 500)
    while (logDiv.children.length > 500) {
        logDiv.removeChild(logDiv.firstChild);
    }
}

async function selecionarPasta() {
    adicionarLog('📂 Abrindo seletor de pasta...', 'info');
    try {
        const response = await fetch('/selecionar_pasta');
        const data = await response.json();
        if (data.caminho) {
            document.getElementById('caminho').value = data.caminho;
            adicionarLog(`📁 Pasta selecionada: ${data.caminho}`, 'success');
            await contarArquivos();
        } else {
            adicionarLog('⚠️ Nenhuma pasta selecionada', 'warning');
        }
    } catch (error) {
        adicionarLog(`❌ Erro ao selecionar pasta: ${error.message}`, 'error');
    }
}

async function contarArquivos() {
    const caminho = document.getElementById('caminho').value;
    if (!caminho) {
        adicionarLog('⚠️ Digite ou selecione um caminho primeiro', 'warning');
        return;
    }
    
    try {
        const response = await fetch('/contar_arquivos', {
            method: 'POST',
            headers: {'Content-Type': 'application/json'},
            body: JSON.stringify({caminho: caminho})
        });
        const data = await response.json();
        document.getElementById('total').innerText = data.total;
        if (data.total > 0) {
            adicionarLog(`📊 Encontrados ${data.total} arquivo(s) Excel para converter`, 'info');
        } else {
            adicionarLog(`⚠️ Nenhum arquivo Excel (.xlsx ou .xls) encontrado!`, 'warning');
        }
    } catch (error) {
        adicionarLog(`❌ Erro ao contar arquivos: ${error.message}`, 'error');
    }
}

async function iniciarConversao() {
    const caminho = document.getElementById('caminho').value;
    if (!caminho) {
        adicionarLog('❌ Selecione ou digite uma pasta primeiro!', 'error');
        return;
    }
    
    if (conversaoAtiva) {
        adicionarLog('⚠️ Já existe uma conversão em andamento!', 'warning');
        return;
    }
    
    const btn = document.getElementById('btnConverter');
    btn.disabled = true;
    btn.innerHTML = '⏳ CONVERTENDO... (não feche a página)';
    
    const progressSection = document.getElementById('progressSection');
    progressSection.style.display = 'block';
    document.getElementById('progressFill').style.width = '0%';
    document.getElementById('statusMsg').innerHTML = 'Iniciando conversão...';
    
    try {
        const response = await fetch('/iniciar_conversao', {
            method: 'POST',
            headers: {'Content-Type': 'application/json'},
            body: JSON.stringify({caminho: caminho})
        });
        
        if (response.ok) {
            conversaoAtiva = true;
            adicionarLog('🚀 Conversão iniciada! Acompanhe o progresso...', 'success');
            iniciarMonitoramento();
        } else {
            const error = await response.json();
            adicionarLog(`❌ Falha ao iniciar: ${error.erro}`, 'error');
            btn.disabled = false;
            btn.innerHTML = '🚀 INICIAR CONVERSÃO (SOBRESCREVER)';
        }
    } catch (error) {
        adicionarLog(`❌ Erro ao iniciar conversão: ${error.message}`, 'error');
        btn.disabled = false;
        btn.innerHTML = '🚀 INICIAR CONVERSÃO (SOBRESCREVER)';
    }
}

async function iniciarMonitoramento() {
    while (conversaoAtiva) {
        await new Promise(resolve => setTimeout(resolve, 500));
        
        try {
            const response = await fetch('/status');
            const status = await response.json();
            
            // Atualizar estatísticas
            document.getElementById('total').innerText = status.total || 0;
            document.getElementById('convertidos').innerText = status.sucesso || 0;
            document.getElementById('falhas').innerText = status.falhas || 0;
            document.getElementById('atual').innerText = status.atual || 0;
            
            // Atualizar barra de progresso
            if (status.total > 0 && status.atual > 0) {
                const percent = (status.atual / status.total * 100).toFixed(0);
                document.getElementById('progressFill').style.width = percent + '%';
                document.getElementById('progressFill').innerHTML = percent + '%';
            }
            
            // Atualizar mensagem de status
            const statusMsg = document.getElementById('statusMsg');
            if (status.mensagem) {
                statusMsg.innerHTML = status.mensagem;
            }
            
            // Adicionar novos logs
            if (status.ultimo_log && status.ultimo_log.id !== ultimoLogId) {
                adicionarLog(status.ultimo_log.mensagem, status.ultimo_log.tipo);
                ultimoLogId = status.ultimo_log.id;
            }
            
            // Verificar se concluiu
            if (status.concluido) {
                adicionarLog(`✅ CONVERSÃO FINALIZADA! ${status.sucesso} convertidos, ${status.falhas} falhas`, 'success');
                conversaoAtiva = false;
                
                const btn = document.getElementById('btnConverter');
                btn.disabled = false;
                btn.innerHTML = '🚀 INICIAR CONVERSÃO (SOBRESCREVER)';
                
                // Reset após 5 segundos
                setTimeout(() => {
                    if (!conversaoAtiva) {
                        document.getElementById('progressSection').style.display = 'none';
                        document.getElementById('atual').innerText = '0';
                    }
                }, 5000);
                break;
            }
            
        } catch (error) {
            console.error('Erro no monitoramento:', error);
            adicionarLog(`⚠️ Erro ao atualizar status: ${error.message}`, 'warning');
        }
    }
}

// Atualizar contagem quando o caminho mudar (com debounce)
let timeoutId;
document.getElementById('caminho').addEventListener('input', function() {
    clearTimeout(timeoutId);
    timeoutId = setTimeout(() => {
        if (this.value) contarArquivos();
    }, 500);
});