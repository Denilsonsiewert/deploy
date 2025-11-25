const express = require('express');
const path = require('path');
const XLSX = require('xlsx');
const fs = require('fs');

const app = express();
const PORT = process.env.PORT || 3000;
const EXCEL_FILE = path.join(__dirname, 'Controle Analítico da Estanhagem - JGS.xlsm');

let dadosCache = [];

// Função para ler dados da aba 'Capa'
function lerPlanilha() {
    try {
        const workbook = XLSX.readFile(EXCEL_FILE);
        const sheet = workbook.Sheets['Capa'];
        const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1 });

        // Procurar linhas relevantes (Tanque, Última Análise, Próxima Análise, Status, Concentração)
        const dados = [];
        jsonData.forEach(row => {
            if (row[1] && typeof row[1] === 'string' && row[1].includes('Tanque')) {
                dados.push({
                    Tanque: row[1],
                    UltimaAnalise: row[5] || '',
                    ProximaAnalise: row[8] || '',
                    Status: row[20] || '',
                    Concentração: row[10] || ''
                });
            }
        });

        dadosCache = dados;
        console.log('Dados atualizados:', dadosCache);
    } catch (error) {
        console.error('Erro ao ler planilha:', error);
    }
}

// Atualizar a cada 5 minutos
setInterval(lerPlanilha, 5 * 60 * 1000);
lerPlanilha();

// Servir frontend
app.use(express.static(path.join(__dirname, 'public')));

// Endpoint para dados
app.get('/dados', (req, res) => {
    res.json(dadosCache);
});

app.listen(PORT, () => console.log(`Servidor rodando na porta ${PORT}`));
