const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const { chain } = require('stream-chain');
const { parser } = require('stream-json');
const { streamArray } = require('stream-json/streamers/StreamArray');

const jsonFolder = 'C:/Users/PREDATOR/Documents/SERVIDOR/GeradorDeExcel';
const jsonFiles = fs.readdirSync(jsonFolder).filter(file => file.endsWith('.json'));

const outputFileName = 'C:/Users/PREDATOR/Documents/SERVIDOR/SaidaExcel/_CBO_achados_RAIS_2026.xlsx';
const maxRowsPerSheet = 1048576;
const batchSize = 10000;

// Função para achatar objetos aninhados
const flattenObject = (obj, prefix = '') => {
    const result = {};
    for (const [key, value] of Object.entries(obj)) {
        if (typeof value === 'object' && value !== null && !Array.isArray(value)) {
            Object.assign(result, flattenObject(value, `${prefix}${key}_`));
        } else {
            result[`${prefix}${key}`] = value;
        }
    }
    return result;
};

// Função para extrair todos os campos de um objeto (incluindo objetos aninhados)
const extractAllFields = (obj) => {
    const flattened = flattenObject(obj);
    
    // Se houver resultado, também extrai os campos do primeiro item
    if (obj.resultado && Array.isArray(obj.resultado) && obj.resultado.length > 0) {
        const resultadoFlattened = flattenObject(obj.resultado[0], 'resultado_');
        Object.assign(flattened, resultadoFlattened);
    }
    
    return new Set(Object.keys(flattened));
};

// PRIMEIRA PASSADA: Identificar todos os campos únicos
async function getAllFieldNames() {
    const allFields = new Set();
    
    for (const jsonFile of jsonFiles) {
        const jsonFilePath = path.join(jsonFolder, jsonFile);
        console.log(`Identificando campos em: ${jsonFile}`);
        
        await new Promise((resolve, reject) => {
            const pipeline = chain([
                fs.createReadStream(jsonFilePath, { encoding: 'utf8' }),
                parser(),
                streamArray()
            ]);
            
            pipeline.on('data', ({ value }) => {
                const fields = extractAllFields(value);
                fields.forEach(field => allFields.add(field));
            });
            
            pipeline.on('end', resolve);
            pipeline.on('error', reject);
        });
    }
    
    // Converter Set para Array e ordenar para consistência
    const sortedFields = Array.from(allFields).sort();
    console.log(`Total de campos únicos encontrados: ${sortedFields.length}`);
    console.log('Campos:', sortedFields.slice(0, 10).join(', ') + (sortedFields.length > 10 ? '...' : ''));
    
    return sortedFields;
}

// SEGUNDA PASSADA: Gerar o Excel com todos os campos fixos
async function generateExcel(allFields) {
    const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({
        filename: outputFileName,
        useStyles: true,
        useSharedStrings: false
    });
    
    let worksheet = workbook.addWorksheet('Dados1');
    let currentRow = 0;
    let sheetNumber = 1;
    let processedCount = 0;
    
    // Adicionar cabeçalho fixo
    worksheet.addRow(allFields).commit();
    currentRow++;
    
    const processBatch = async (batch) => {
        for (const objeto of batch) {
            if (currentRow >= maxRowsPerSheet) {
                worksheet.commit();
                sheetNumber++;
                worksheet = workbook.addWorksheet(`Dados${sheetNumber}`);
                worksheet.addRow(allFields).commit();
                currentRow = 1;
            }
            
            // Achatar o objeto atual
            let flattenedData = flattenObject(objeto);
            
            if (objeto.resultado && Array.isArray(objeto.resultado) && objeto.resultado.length > 0) {
                const resultadoFlattened = flattenObject(objeto.resultado[0], 'resultado_');
                Object.assign(flattenedData, resultadoFlattened);
            }
            
            // Construir linha mantendo a ordem dos campos
            const row = allFields.map(fieldName => {
                const value = flattenedData[fieldName];
                // Tratar valores undefined/null
                if (value === undefined || value === null) {
                    return '';
                }
                return value;
            });
            
            worksheet.addRow(row).commit();
            currentRow++;
            processedCount++;
            
            if (processedCount % 10000 === 0) {
                console.log(`Processados ${processedCount} registros...`);
            }
        }
    };
    
    for (const jsonFile of jsonFiles) {
        const jsonFilePath = path.join(jsonFolder, jsonFile);
        console.log(`Processando arquivo: ${jsonFile}`);
        
        await new Promise((resolve, reject) => {
            const pipeline = chain([
                fs.createReadStream(jsonFilePath, { encoding: 'utf8' }),
                parser(),
                streamArray()
            ]);
            
            let batch = [];
            
            pipeline.on('data', ({ value }) => {
                batch.push(value);
                
                if (batch.length >= batchSize) {
                    const batchToProcess = [...batch];
                    batch = [];
                    processBatch(batchToProcess).catch(reject);
                }
            });
            
            pipeline.on('end', async () => {
                if (batch.length > 0) {
                    await processBatch(batch);
                }
                resolve();
            });
            
            pipeline.on('error', reject);
        });
    }
    
    console.log(`Total de registros processados: ${processedCount}`);
    
    worksheet.commit();
    await workbook.commit();
    console.log('Excel gerado com sucesso!');
}

// Função principal
(async () => {
    try {
        console.log('INICIANDO PROCESSO...');
        console.log('Passo 1: Identificando todos os campos únicos...');
        const allFields = await getAllFieldNames();
        
        console.log('\nPasso 2: Gerando arquivo Excel com campos fixos...');
        await generateExcel(allFields);
        
        console.log('\n✅ CONVERSÃO CONCLUÍDA COM SUCESSO!');
    } catch (error) {
        console.error('❌ Erro durante o processo:', error);
    }
})();