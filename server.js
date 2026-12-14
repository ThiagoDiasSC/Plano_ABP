require('dotenv').config();

const express = require('express');
const fs = require('fs');
const path = require('path');
const { Pool } = require('pg');
const XLSX = require('xlsx');
const nodemailer = require('nodemailer');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ extended: true, limit: '50mb' }));

// Servir arquivos estáticos da pasta raiz Plano ABP
app.use(express.static(path.join(__dirname)));

// Conexão com o banco PostgreSQL (Supabase com SSL ou Local)
const dbHost = process.env.DB_HOST || 'localhost';
const dbName = process.env.DB_NAME || 'ABP';
const isLocalDb = dbHost === 'localhost' || dbHost === '127.0.0.1';

const pool = process.env.DATABASE_URL
  ? new Pool({
      connectionString: process.env.DATABASE_URL,
      ssl: { rejectUnauthorized: false }
    })
  : new Pool({
      host: dbHost,
      port: Number(process.env.DB_PORT || 5432),
      database: dbName,
      user: process.env.DB_USER || 'postgres',
      password: process.env.DB_PASSWORD || '230499@Sc',
      ssl: isLocalDb ? false : { rejectUnauthorized: false }
    });

pool.connect()
  .then((client) => {
    const hostInfo = process.env.DATABASE_URL ? 'DATABASE_URL (Supabase)' : dbHost;
    console.log(`Conectado ao PostgreSQL — host: ${hostInfo} | banco: ${dbName}`);
    client.release();
  })
  .catch((err) => {
    console.error('Erro ao conectar no PostgreSQL:', err.message);
  });

// Configuração SMTP para envio de e-mail de redefinição de senha
const smtpConfig = {
  host: process.env.SMTP_HOST || 'megagiromg.com.br',
  port: Number(process.env.SMTP_PORT || 465),
  secure: process.env.SMTP_SECURE ? process.env.SMTP_SECURE === 'true' : true,
  auth: {
    user: process.env.SMTP_USER || 'reset_senha@megagiromg.com.br',
    pass: process.env.SMTP_PASS || '230499@Sc'
  }
};

const mailTransporter = nodemailer.createTransport(smtpConfig);

const PERFIS_VALIDOS = [
  'Administrador',
  'Analista',
  'Diretor',
  'Gerente',
  'Supervisor'
];

const STATUS_VALIDOS = ['Ativo', 'Inativo'];

const MESES_BM_VALIDOS = [
  'JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN',
  'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ'
];

function sanitizarUsuarioPublico(row) {
  return {
    id: row.id,
    nome: row.nome,
    email: row.email,
    perfil: row.perfil,
    status: row.status
  };
}

function normalizarChaveColuna(chave) {
  return String(chave || '')
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^A-Z0-9]+/g, ' ')
    .trim();
}

function pegarValorLinha(rowMap, ...nomesPossiveis) {
  for (const nome of nomesPossiveis) {
    const chaveNormalizada = normalizarChaveColuna(nome);
    if (Object.prototype.hasOwnProperty.call(rowMap, chaveNormalizada)) {
      const val = rowMap[chaveNormalizada];
      if (val !== undefined && val !== null && String(val).trim() !== '') {
        return val;
      }
    }
  }
  return null;
}

function parseNumero(valor, padrao = null) {
  if (valor === null || valor === undefined || valor === '') return padrao;
  if (typeof valor === 'number') return Number.isFinite(valor) ? valor : padrao;

  const limpo = String(valor)
    .trim()
    .replace(/\s+/g, '')
    .replace(',', '.');
  const num = Number(limpo);
  return Number.isFinite(num) ? num : padrao;
}

function parseInteiro(valor, padrao = null) {
  const num = parseNumero(valor, null);
  if (num === null) return padrao;
  return Number.isInteger(num) ? num : Math.trunc(num);
}

function extrairAnoDeNomeArquivo(nomeArquivo) {
  const match = String(nomeArquivo || '').match(/\b(20\d{2})\b/);
  return match ? Number(match[1]) : null;
}

function lerLinhasExcel(fileBase64, abaPreferida) {
  const buffer = Buffer.from(fileBase64, 'base64');
  const workbook = XLSX.read(buffer, { type: 'buffer' });
  const nomeAba =
    workbook.SheetNames.find((s) => s.trim().toLowerCase() === abaPreferida.toLowerCase()) ||
    workbook.SheetNames[0];

  if (!nomeAba) {
    throw new Error('Nenhuma aba encontrada na planilha.');
  }

  const sheet = workbook.Sheets[nomeAba];
  const rowsBrutas = XLSX.utils.sheet_to_json(sheet, { defval: null });

  return rowsBrutas.map((rawRow) => {
    const map = {};
    for (const [k, v] of Object.entries(rawRow)) {
      map[normalizarChaveColuna(k)] = v;
    }
    return map;
  });
}

async function registrarLogImportacao(client, tipoArquivo, nomeArquivo, totalRegistros) {
  await client.query(
    `INSERT INTO public.logs_importacao (tipo_arquivo, nome_arquivo, total_registros, importado_em)
     VALUES ($1, $2, $3, CURRENT_TIMESTAMP)
     ON CONFLICT (tipo_arquivo)
     DO UPDATE SET
       nome_arquivo = EXCLUDED.nome_arquivo,
       total_registros = EXCLUDED.total_registros,
       importado_em = CURRENT_TIMESTAMP`,
    [tipoArquivo, nomeArquivo, totalRegistros]
  );
}

async function garantirTabelaBaseMc(clientOrPool = pool) {
  await clientOrPool.query(`
    CREATE TABLE IF NOT EXISTS public.base_mc (
      id BIGSERIAL PRIMARY KEY,
      ano INTEGER NOT NULL CHECK (ano >= 2000 AND ano <= 2100),
      mes VARCHAR(20) NOT NULL,
      regional_praca VARCHAR(100),
      cod_vendedor VARCHAR(30),
      cod_cliente VARCHAR(30),
      cliente TEXT,
      segmento VARCHAR(120),
      cod_material VARCHAR(40),
      marca VARCHAR(100),
      descricao_material TEXT,
      bon_rev NUMERIC(14, 4) NOT NULL DEFAULT 0,
      bon_fab NUMERIC(14, 4) NOT NULL DEFAULT 0,
      qtd_vda_s_bon NUMERIC(14, 4) NOT NULL DEFAULT 0,
      qtd_vda NUMERIC(14, 4) NOT NULL DEFAULT 0,
      aftt NUMERIC(14, 4) NOT NULL DEFAULT 0,
      val_vda NUMERIC(14, 2) NOT NULL DEFAULT 0,
      qtd_vda_med1 NUMERIC(14, 4) NOT NULL DEFAULT 0,
      nome_arquivo VARCHAR(255),
      criado_em TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    CREATE INDEX IF NOT EXISTS idx_base_mc_ano_mes
      ON public.base_mc (ano, mes);

    CREATE INDEX IF NOT EXISTS idx_base_mc_cod_material
      ON public.base_mc (cod_material);
  `);
}

function formatarDataHoraBR(valorData) {
  if (!valorData) return null;
  const dt = new Date(valorData);
  if (Number.isNaN(dt.getTime())) return null;
  return dt.toLocaleString('pt-BR', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit'
  });
}

function obterBaseUrlAplicacao(req) {
  if (process.env.APP_BASE_URL) {
    return String(process.env.APP_BASE_URL).replace(/\/+$/, '');
  }
  const host = req.get('host') || `localhost:${PORT}`;
  const protocolo = req.headers['x-forwarded-proto'] || req.protocol || 'http';
  return `${protocolo}://${host}`;
}

function extrairMlDeEmbalagem(embalagemTexto) {
  if (embalagemTexto === null || embalagemTexto === undefined) return null;
  const raw = String(embalagemTexto).trim().toUpperCase();
  if (!raw) return null;

  const match = raw.match(/(\d+(?:[.,]\d+)?)/);
  if (!match) return null;

  const num = Number(match[1].replace(',', '.'));
  if (!Number.isFinite(num) || num <= 0) return null;

  // Se vier explicitamente como litro (ex.: 1L, 1,5L, 2LT) e não como ML, converte L -> mL
  const temLitro = /\bL\b|\bLT\b|\bLITRO/.test(raw) && !/ML/.test(raw);
  return temLitro ? num * 1000 : num;
}

function calcularCaixasDeFullYearHl(fullYearHl, embalagemTexto, qtdUnidadesCaixa) {
  const hl = Number(fullYearHl);
  const ml = extrairMlDeEmbalagem(embalagemTexto);
  const qtd = Number(qtdUnidadesCaixa);

  if (!Number.isFinite(hl) || !ml || ml <= 0 || !Number.isFinite(qtd) || qtd <= 0) {
    return null;
  }

  // FULL YEAR (hL) * 100.000 / (mL por unidade * unidades por caixa)
  return (hl * 100000) / (ml * qtd);
}

// Consultar anos disponíveis exclusivamente na tabela abp_sku do banco
app.get('/api/resumo/anos', async (req, res) => {
  try {
    const result = await pool.query(`
      SELECT DISTINCT ano
      FROM public.abp_sku
      WHERE ano IS NOT NULL
      ORDER BY ano DESC
    `);

    const anos = result.rows.map((r) => Number(r.ano)).filter(Boolean);
    return res.json({ success: true, anos });
  } catch (err) {
    console.error('Erro ao consultar anos disponíveis em public.abp_sku:', err);
    return res.status(500).json({
      success: false,
      message: 'Erro ao consultar anos disponíveis.'
    });
  }
});

// Consultar campos da tabela abp_sku agrupados por SKU e MÊS + CMV + BM% + CAIXA + Base MC
app.get('/api/resumo/abp-sku', async (req, res) => {
  const anoRaw = req.query.ano;
  const ano = anoRaw ? Number(anoRaw) : null;

  if (anoRaw && (!Number.isInteger(ano) || ano < 2000)) {
    return res.status(400).json({
      success: false,
      message: 'Ano inválido para consulta do resumo.'
    });
  }

  try {
    await garantirTabelaBaseMc();

    const params = [];
    let whereAbpSql = '';
    let whereCmvSql = '';
    let whereBmSql = '';
    let whereMcSql = '';

    if (ano) {
      params.push(ano);
      whereAbpSql = 'WHERE ano = $1';
      whereCmvSql = 'WHERE ano = $1';
      whereBmSql = 'WHERE ano = $1';
      whereMcSql = 'WHERE ano = $1';
    }

    const sql = `
      WITH agrupado AS (
        SELECT
          COALESCE(TRIM(s.sku::text), '') AS sku,
          COALESCE(MAX(NULLIF(TRIM(s.marca::text), '')), '') AS marca,
          COALESCE(MAX(NULLIF(TRIM(s.sabor::text), '')), '') AS sabor,
          COALESCE(MAX(NULLIF(TRIM(s.packtype_merchan::text), '')), '') AS packtype_merchan,
          COALESCE(MAX(NULLIF(TRIM(s.packtype_i::text), '')), '') AS packtype,
          COALESCE(TRIM(s.embalagem::text), '') AS embalagem,
          COALESCE(TRIM(s.mes::text), '') AS mes,
          COALESCE(SUM(
            CASE
              WHEN s.full_year IS NULL OR TRIM(s.full_year::text) = '' THEN 0::numeric
              ELSE REPLACE(REPLACE(TRIM(s.full_year::text), ' ', ''), ',', '.')::numeric
            END
          ), 0)::numeric AS full_year,
          s.ano
        FROM public.abp_sku s
        ${whereAbpSql}
        GROUP BY
          s.ano,
          COALESCE(TRIM(s.sku::text), ''),
          COALESCE(TRIM(s.mes::text), ''),
          COALESCE(TRIM(s.embalagem::text), '')
      ),
      base_mc_agrupada AS (
        SELECT
          ano,
          UPPER(TRIM(COALESCE(cod_material::text, ''))) AS cod_material_norm,
          CASE UPPER(TRIM(COALESCE(mes::text, '')))
            WHEN 'JANEIRO' THEN 'JAN' WHEN '01' THEN 'JAN' WHEN '1' THEN 'JAN'
            WHEN 'FEVEREIRO' THEN 'FEV' WHEN '02' THEN 'FEV' WHEN '2' THEN 'FEV'
            WHEN 'MARÇO' THEN 'MAR' WHEN 'MARCO' THEN 'MAR' WHEN '03' THEN 'MAR' WHEN '3' THEN 'MAR'
            WHEN 'ABRIL' THEN 'ABR' WHEN '04' THEN 'ABR' WHEN '4' THEN 'ABR'
            WHEN 'MAIO' THEN 'MAI' WHEN '05' THEN 'MAI' WHEN '5' THEN 'MAI'
            WHEN 'JUNHO' THEN 'JUN' WHEN '06' THEN 'JUN' WHEN '6' THEN 'JUN'
            WHEN 'JULHO' THEN 'JUL' WHEN '07' THEN 'JUL' WHEN '7' THEN 'JUL'
            WHEN 'AGOSTO' THEN 'AGO' WHEN '08' THEN 'AGO' WHEN '8' THEN 'AGO'
            WHEN 'SETEMBRO' THEN 'SET' WHEN '09' THEN 'SET' WHEN '9' THEN 'SET'
            WHEN 'OUTUBRO' THEN 'OUT' WHEN '10' THEN 'OUT'
            WHEN 'NOVEMBRO' THEN 'NOV' WHEN '11' THEN 'NOV'
            WHEN 'DEZEMBRO' THEN 'DEZ' WHEN '12' THEN 'DEZ'
            ELSE UPPER(TRIM(COALESCE(mes::text, '')))
          END AS mes_norm,
          COALESCE(SUM(COALESCE(aftt, 0)), 0)::numeric AS aftt,
          COALESCE(SUM(COALESCE(val_vda, 0)), 0)::numeric AS val_venda,
          COALESCE(SUM(COALESCE(qtd_vda_med1, 0)), 0)::numeric AS vend_hl,
          COALESCE(SUM(COALESCE(qtd_vda, 0)), 0)::numeric AS vend_caixa
        FROM public.base_mc
        ${whereMcSql}
        GROUP BY
          ano,
          UPPER(TRIM(COALESCE(cod_material::text, ''))),
          CASE UPPER(TRIM(COALESCE(mes::text, '')))
            WHEN 'JANEIRO' THEN 'JAN' WHEN '01' THEN 'JAN' WHEN '1' THEN 'JAN'
            WHEN 'FEVEREIRO' THEN 'FEV' WHEN '02' THEN 'FEV' WHEN '2' THEN 'FEV'
            WHEN 'MARÇO' THEN 'MAR' WHEN 'MARCO' THEN 'MAR' WHEN '03' THEN 'MAR' WHEN '3' THEN 'MAR'
            WHEN 'ABRIL' THEN 'ABR' WHEN '04' THEN 'ABR' WHEN '4' THEN 'ABR'
            WHEN 'MAIO' THEN 'MAI' WHEN '05' THEN 'MAI' WHEN '5' THEN 'MAI'
            WHEN 'JUNHO' THEN 'JUN' WHEN '06' THEN 'JUN' WHEN '6' THEN 'JUN'
            WHEN 'JULHO' THEN 'JUL' WHEN '07' THEN 'JUL' WHEN '7' THEN 'JUL'
            WHEN 'AGOSTO' THEN 'AGO' WHEN '08' THEN 'AGO' WHEN '8' THEN 'AGO'
            WHEN 'SETEMBRO' THEN 'SET' WHEN '09' THEN 'SET' WHEN '9' THEN 'SET'
            WHEN 'OUTUBRO' THEN 'OUT' WHEN '10' THEN 'OUT'
            WHEN 'NOVEMBRO' THEN 'NOV' WHEN '11' THEN 'NOV'
            WHEN 'DEZEMBRO' THEN 'DEZ' WHEN '12' THEN 'DEZ'
            ELSE UPPER(TRIM(COALESCE(mes::text, '')))
          END
      ),
      cmv_por_codigo AS (
        SELECT
          ano,
          COALESCE(TRIM(codigo::text), '') AS codigo,
          MAX(
            CASE
              WHEN qtd IS NULL OR TRIM(qtd::text) = '' THEN NULL::numeric
              ELSE REPLACE(REPLACE(TRIM(qtd::text), ' ', ''), ',', '.')::numeric
            END
          ) AS qtd,
          MAX(
            CASE
              WHEN ttv_medio IS NULL OR TRIM(ttv_medio::text) = '' THEN NULL::numeric
              ELSE REPLACE(REPLACE(TRIM(ttv_medio::text), ' ', ''), ',', '.')::numeric
            END
          ) AS ttv_medio,
          MAX(
            CASE
              WHEN cmv_new IS NULL OR TRIM(cmv_new::text) = '' THEN NULL::numeric
              ELSE REPLACE(REPLACE(TRIM(cmv_new::text), ' ', ''), ',', '.')::numeric
            END
          ) AS cmv_new,
          MAX(
            CASE
              WHEN mkup_pct IS NULL OR TRIM(mkup_pct::text) = '' THEN NULL::numeric
              ELSE REPLACE(REPLACE(REPLACE(TRIM(mkup_pct::text), '%', ''), ' ', ''), ',', '.')::numeric
            END
          ) AS mkup_pct
        FROM public.cmv
        ${whereCmvSql}
        GROUP BY
          ano,
          COALESCE(TRIM(codigo::text), '')
      ),
      bm_por_ano_mes AS (
        SELECT
          ano,
          UPPER(TRIM(mes::text)) AS mes_norm,
          MAX(ow)::numeric AS ow,
          MAX(rgb)::numeric AS rgb
        FROM public.bm_percentual
        ${whereBmSql}
        GROUP BY
          ano,
          UPPER(TRIM(mes::text))
      )
      SELECT
        a.sku,
        a.marca,
        a.sabor,
        a.packtype_merchan,
        a.packtype,
        a.embalagem,
        a.mes,
        a.full_year,
        a.ano,
        COALESCE(mc.aftt, 0)::numeric AS aftt,
        COALESCE(mc.val_venda, 0)::numeric AS val_venda,
        COALESCE(mc.vend_hl, 0)::numeric AS vend_hl,
        COALESCE(mc.vend_caixa, 0)::numeric AS vend_caixa,
        c.qtd,
        c.ttv_medio,
        c.cmv_new,
        c.mkup_pct,
        CASE
          WHEN UPPER(TRIM(a.packtype)) = 'OW' THEN bm.ow
          WHEN UPPER(TRIM(a.packtype)) IN ('RGB', 'RETORNÁVEL', 'RETORNAVEL') THEN bm.rgb
          ELSE NULL::numeric
        END AS bm_pct
      FROM agrupado a
      LEFT JOIN base_mc_agrupada mc
        ON UPPER(TRIM(a.sku)) = mc.cod_material_norm
       AND (
         CASE UPPER(TRIM(a.mes))
           WHEN 'JANEIRO' THEN 'JAN' WHEN '01' THEN 'JAN' WHEN '1' THEN 'JAN'
           WHEN 'FEVEREIRO' THEN 'FEV' WHEN '02' THEN 'FEV' WHEN '2' THEN 'FEV'
           WHEN 'MARÇO' THEN 'MAR' WHEN 'MARCO' THEN 'MAR' WHEN '03' THEN 'MAR' WHEN '3' THEN 'MAR'
           WHEN 'ABRIL' THEN 'ABR' WHEN '04' THEN 'ABR' WHEN '4' THEN 'ABR'
           WHEN 'MAIO' THEN 'MAI' WHEN '05' THEN 'MAI' WHEN '5' THEN 'MAI'
           WHEN 'JUNHO' THEN 'JUN' WHEN '06' THEN 'JUN' WHEN '6' THEN 'JUN'
           WHEN 'JULHO' THEN 'JUL' WHEN '07' THEN 'JUL' WHEN '7' THEN 'JUL'
           WHEN 'AGOSTO' THEN 'AGO' WHEN '08' THEN 'AGO' WHEN '8' THEN 'AGO'
           WHEN 'SETEMBRO' THEN 'SET' WHEN '09' THEN 'SET' WHEN '9' THEN 'SET'
           WHEN 'OUTUBRO' THEN 'OUT' WHEN '10' THEN 'OUT'
           WHEN 'NOVEMBRO' THEN 'NOV' WHEN '11' THEN 'NOV'
           WHEN 'DEZEMBRO' THEN 'DEZ' WHEN '12' THEN 'DEZ'
           ELSE UPPER(TRIM(a.mes))
         END
       ) = mc.mes_norm
       AND (a.ano IS NOT DISTINCT FROM mc.ano)
      LEFT JOIN cmv_por_codigo c
        ON a.sku = c.codigo
       AND (a.ano IS NOT DISTINCT FROM c.ano)
      LEFT JOIN bm_por_ano_mes bm
        ON UPPER(TRIM(a.mes)) = bm.mes_norm
       AND (a.ano IS NOT DISTINCT FROM bm.ano)
      ORDER BY
        a.sku ASC,
        CASE UPPER(a.mes)
          WHEN 'JAN' THEN 1 WHEN 'JANEIRO' THEN 1 WHEN '01' THEN 1 WHEN '1' THEN 1
          WHEN 'FEV' THEN 2 WHEN 'FEVEREIRO' THEN 2 WHEN '02' THEN 2 WHEN '2' THEN 2
          WHEN 'MAR' THEN 3 WHEN 'MARÇO' THEN 3 WHEN 'MARCO' THEN 3 WHEN '03' THEN 3 WHEN '3' THEN 3
          WHEN 'ABR' THEN 4 WHEN 'ABRIL' THEN 4 WHEN '04' THEN 4 WHEN '4' THEN 4
          WHEN 'MAI' THEN 5 WHEN 'MAIO' THEN 5 WHEN '05' THEN 5 WHEN '5' THEN 5
          WHEN 'JUN' THEN 6 WHEN 'JUNHO' THEN 6 WHEN '06' THEN 6 WHEN '6' THEN 6
          WHEN 'JUL' THEN 7 WHEN 'JULHO' THEN 7 WHEN '07' THEN 7 WHEN '7' THEN 7
          WHEN 'AGO' THEN 8 WHEN 'AGOSTO' THEN 8 WHEN '08' THEN 8 WHEN '8' THEN 8
          WHEN 'SET' THEN 9 WHEN 'SETEMBRO' THEN 9 WHEN '09' THEN 9 WHEN '9' THEN 9
          WHEN 'OUT' THEN 10 WHEN 'OUTUBRO' THEN 10 WHEN '10' THEN 10
          WHEN 'NOV' THEN 11 WHEN 'NOVEMBRO' THEN 11 WHEN '11' THEN 11
          WHEN 'DEZ' THEN 12 WHEN 'DEZEMBRO' THEN 12 WHEN '12' THEN 12
          ELSE 99
        END ASC,
        a.mes ASC
    `;

    const result = await pool.query(sql, params);

    const linhas = result.rows.map((r) => {
      const fullYear = Number(r.full_year || 0);
      const aftt = Number(r.aftt || 0);
      const valVenda = Number(r.val_venda || 0);
      const vendHl = Number(r.vend_hl || 0);
      const vendCaixa = Number(r.vend_caixa || 0);
      const qtd = r.qtd !== null && r.qtd !== undefined ? Number(r.qtd) : null;
      const caixa = calcularCaixasDeFullYearHl(fullYear, r.embalagem, qtd);

      return {
        sku: r.sku,
        marca: r.marca,
        sabor: r.sabor,
        packtype_merchan: r.packtype_merchan,
        packtype: r.packtype,
        embalagem: r.embalagem,
        mes: r.mes,
        full_year: fullYear,
        aftt,
        val_venda: valVenda,
        vend_hl: vendHl,
        vend_caixa: vendCaixa,
        ano: r.ano ? Number(r.ano) : ano,
        qtd,
        caixa,
        ttv: r.ttv_medio !== null && r.ttv_medio !== undefined ? Number(r.ttv_medio) : null,
        cmv: r.cmv_new !== null && r.cmv_new !== undefined ? Number(r.cmv_new) : null,
        mkup_pct: r.mkup_pct !== null && r.mkup_pct !== undefined ? Number(r.mkup_pct) : null,
        bm_pct: r.bm_pct !== null && r.bm_pct !== undefined ? Number(r.bm_pct) : null
      };
    });

    return res.json({
      success: true,
      ano,
      totalRegistros: linhas.length,
      linhas
    });
  } catch (err) {
    console.error('Erro ao consultar resumo abp_sku por SKU e MÊS:', err);
    return res.status(500).json({
      success: false,
      message: `Erro ao carregar os dados de abp_sku para o resumo: ${err.message}`
    });
  }
});

// Consultar últimas importações registradas no banco
app.get('/api/importacoes/ultimas', async (req, res) => {
  try {
    const result = await pool.query(
      `SELECT tipo_arquivo, nome_arquivo, total_registros, importado_em
       FROM public.logs_importacao
       WHERE tipo_arquivo IN ('abp_sku', 'base_mc', 'cmv')`
    );

    const mapa = {};
    for (const row of result.rows) {
      mapa[row.tipo_arquivo] = {
        nomeArquivo: row.nome_arquivo,
        totalRegistros: Number(row.total_registros || 0),
        importadoEm: formatarDataHoraBR(row.importado_em)
      };
    }

    return res.json({
      success: true,
      ultimas: {
        resumoAnoAbp: mapa.abp_sku || null,
        baseMc: mapa.base_mc || null,
        cmv: mapa.cmv || null
      }
    });
  } catch (err) {
    console.error('Erro ao buscar últimas importações no banco:', err);
    return res.status(500).json({
      success: false,
      message: 'Erro ao consultar últimas importações no banco de dados.'
    });
  }
});

// Importar Base MC (adiciona os registros do mês/ano sem excluir dados anteriores nem o arquivo)
app.post('/api/importacoes/base-mc', async (req, res) => {
  const { fileName, fileBase64, mes: mesRaw, ano: anoRaw } = req.body || {};

  if (!fileBase64) {
    return res.status(400).json({
      success: false,
      message: 'Arquivo da Base MC não enviado ou inválido.'
    });
  }

  const mes = String(mesRaw || '').trim().toUpperCase();
  const ano = parseInteiro(anoRaw, null);

  if (!MESES_BM_VALIDOS.includes(mes)) {
    return res.status(400).json({
      success: false,
      message: 'Mês inválido. Selecione um mês entre JAN e DEZ.'
    });
  }

  if (!ano || ano < 2000 || ano > 2100) {
    return res.status(400).json({
      success: false,
      message: 'Ano inválido para importação da Base MC.'
    });
  }

  const client = await pool.connect();
  try {
    await garantirTabelaBaseMc(client);

    const buffer = Buffer.from(fileBase64, 'base64');
    const workbook = XLSX.read(buffer, { type: 'buffer' });
    const nomeAba =
      workbook.SheetNames.find((s) => s.trim().toLowerCase() === 'plan1') ||
      workbook.SheetNames[0];

    if (!nomeAba) {
      throw new Error('Nenhuma aba encontrada na planilha da Base MC.');
    }

    const sheet = workbook.Sheets[nomeAba];
    const matriz = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null });
    const linhasDados = matriz.slice(2);

    const registros = [];
    for (const row of linhasDados) {
      if (!Array.isArray(row) || row.length < 8) continue;

      const regionalPraca = row[0] !== null && row[0] !== undefined ? String(row[0]).trim() : '';
      const codVendedor = row[1] !== null && row[1] !== undefined ? String(row[1]).trim() : '';
      const codCliente = row[2] !== null && row[2] !== undefined ? String(row[2]).trim() : '';
      const cliente = row[3] !== null && row[3] !== undefined ? String(row[3]).trim() : '';
      const segmento = row[4] !== null && row[4] !== undefined ? String(row[4]).trim() : '';
      const codMaterial = row[5] !== null && row[5] !== undefined ? String(row[5]).trim() : '';
      const marca = row[6] !== null && row[6] !== undefined ? String(row[6]).trim() : '';
      const descricaoMaterial = row[7] !== null && row[7] !== undefined ? String(row[7]).trim() : '';

      const bonRev = parseNumero(row[8], 0);
      const bonFab = parseNumero(row[9], 0);
      const qtdVdaSBon = parseNumero(row[10], 0);
      const qtdVda = parseNumero(row[11], 0);
      const aftt = parseNumero(row[12], 0);
      const valVda = parseNumero(row[13], 0);
      const qtdVdaMed1 = parseNumero(row[14], 0);

      const temConteudo =
        regionalPraca || codVendedor || codCliente || cliente ||
        codMaterial || marca || descricaoMaterial || qtdVda !== 0 || valVda !== 0;

      if (!temConteudo) continue;

      registros.push({
        ano,
        mes,
        regional_praca: regionalPraca || null,
        cod_vendedor: codVendedor || null,
        cod_cliente: codCliente || null,
        cliente: cliente || null,
        segmento: segmento || null,
        cod_material: codMaterial || null,
        marca: marca || null,
        descricao_material: descricaoMaterial || null,
        bon_rev: bonRev,
        bon_fab: bonFab,
        qtd_vda_s_bon: qtdVdaSBon,
        qtd_vda: qtdVda,
        aftt,
        val_vda: valVda,
        qtd_vda_med1: qtdVdaMed1,
        nome_arquivo: fileName || `Base MC - ${mes}.xlsx`
      });
    }

    if (registros.length === 0) {
      return res.status(400).json({
        success: false,
        message: 'Nenhum registro válido encontrado na planilha da Base MC.'
      });
    }

    await client.query('BEGIN');

    const batchSize = 500;
    for (let i = 0; i < registros.length; i += batchSize) {
      const lote = registros.slice(i, i + batchSize);
      const values = [];
      const placeholders = lote.map((r, idx) => {
        const base = idx * 18;
        values.push(
          r.ano,
          r.mes,
          r.regional_praca,
          r.cod_vendedor,
          r.cod_cliente,
          r.cliente,
          r.segmento,
          r.cod_material,
          r.marca,
          r.descricao_material,
          r.bon_rev,
          r.bon_fab,
          r.qtd_vda_s_bon,
          r.qtd_vda,
          r.aftt,
          r.val_vda,
          r.qtd_vda_med1,
          r.nome_arquivo
        );
        const cols = Array.from({ length: 18 }, (_, cIdx) => `$${base + cIdx + 1}`);
        return `(${cols.join(', ')})`;
      });

      await client.query(
        `INSERT INTO public.base_mc (
          ano, mes, regional_praca, cod_vendedor, cod_cliente, cliente,
          segmento, cod_material, marca, descricao_material,
          bon_rev, bon_fab, qtd_vda_s_bon, qtd_vda, aftt, val_vda, qtd_vda_med1,
          nome_arquivo
        ) VALUES ${placeholders.join(', ')}`,
        values
      );
    }

    await registrarLogImportacao(
      client,
      'base_mc',
      `${fileName || `Base MC - ${mes}.xlsx`} (${mes}/${ano})`,
      registros.length
    );
    await client.query('COMMIT');

    return res.json({
      success: true,
      message: `Base MC (${mes}/${ano}) importada com sucesso! (${registros.length} registros adicionados)`,
      mes,
      ano,
      totalRegistros: registros.length,
      importadoEm: formatarDataHoraBR(new Date())
    });
  } catch (err) {
    await client.query('ROLLBACK').catch(() => {});
    console.error('Erro ao importar Base MC:', err);
    return res.status(500).json({
      success: false,
      message: `Erro ao importar Base MC: ${err.message}`
    });
  } finally {
    client.release();
  }
});

// Importar ABP SKU.xlsx (substitui apenas o(s) ano(s) do arquivo, preservando os demais anos)
app.post('/api/importacoes/abp-sku', async (req, res) => {
  const { fileName, fileBase64 } = req.body || {};

  if (!fileBase64) {
    return res.status(400).json({
      success: false,
      message: 'Arquivo não enviado ou inválido.'
    });
  }

  const anoArquivo = extrairAnoDeNomeArquivo(fileName);
  const anoPadrao = anoArquivo || new Date().getFullYear();

  const client = await pool.connect();
  try {
    const linhas = lerLinhasExcel(fileBase64, 'Export');

    const registros = linhas
      .map((row) => {
        const contrato = parseInteiro(pegarValorLinha(row, 'CONTRATO'), null);
        const codigoSap = pegarValorLinha(row, 'CÓDIGO SAP', 'CODIGO SAP');
        const nomeFantasia = pegarValorLinha(row, 'NOME FANTASIA (HNK)', 'NOME FANTASIA');
        const categoria = pegarValorLinha(row, 'CATEGORIA');
        const segmento = pegarValorLinha(row, 'SEGMENTO');
        const sku = pegarValorLinha(row, 'SKU');
        const marca = pegarValorLinha(row, 'MARCA');
        const sabor = pegarValorLinha(row, 'SABOR');
        const packtypeMerchan = pegarValorLinha(row, 'PACKTYPE MERCHAN');
        const packtypeI = pegarValorLinha(row, 'PACKTYPE I');
        const embalagem = pegarValorLinha(row, 'EMBALAGEM');
        const mes = pegarValorLinha(row, 'MES', 'MÊS');
        const anoLinha = parseInteiro(pegarValorLinha(row, 'ANO', 'EXERCICIO', 'EXERCÍCIO'), null);
        const anoFinal = anoLinha || anoPadrao;
        const fullYear = parseNumero(pegarValorLinha(row, 'FULL YEAR'), null);

        const temDados =
          contrato !== null || codigoSap || sku || marca || fullYear !== null;

        if (!temDados) return null;

        return {
          contrato,
          codigo_sap: codigoSap !== null ? String(codigoSap).trim() : null,
          nome_fantasia_hnk: nomeFantasia !== null ? String(nomeFantasia).trim() : null,
          categoria: categoria !== null ? String(categoria).trim() : null,
          segmento: segmento !== null ? String(segmento).trim() : null,
          sku: sku !== null ? String(sku).trim() : null,
          marca: marca !== null ? String(marca).trim() : null,
          sabor: sabor !== null ? String(sabor).trim() : null,
          packtype_merchan: packtypeMerchan !== null ? String(packtypeMerchan).trim() : null,
          packtype_i: packtypeI !== null ? String(packtypeI).trim() : null,
          embalagem: embalagem !== null ? String(embalagem).trim() : null,
          mes: mes !== null ? String(mes).trim() : null,
          ano: anoFinal,
          full_year: fullYear
        };
      })
      .filter(Boolean);

    const anosDoArquivo = Array.from(
      new Set(registros.map((r) => r.ano).filter((a) => Number.isInteger(a)))
    );

    await client.query('BEGIN');

    if (anosDoArquivo.length > 0) {
      await client.query(
        `DELETE FROM public.abp_sku WHERE ano = ANY($1::int[])`,
        [anosDoArquivo]
      );
    }

    const insertSql = `
      INSERT INTO public.abp_sku (
        contrato, codigo_sap, nome_fantasia_hnk, categoria, segmento,
        sku, marca, sabor, packtype_merchan, packtype_i,
        embalagem, mes, ano, full_year
      ) VALUES (
        $1, $2, $3, $4, $5,
        $6, $7, $8, $9, $10,
        $11, $12, $13, $14
      )
    `;

    for (const r of registros) {
      await client.query(insertSql, [
        r.contrato,
        r.codigo_sap,
        r.nome_fantasia_hnk,
        r.categoria,
        r.segmento,
        r.sku,
        r.marca,
        r.sabor,
        r.packtype_merchan,
        r.packtype_i,
        r.embalagem,
        r.mes,
        r.ano,
        r.full_year
      ]);
    }

    await registrarLogImportacao(client, 'abp_sku', fileName || 'ABP SKU.xlsx', registros.length);
    await client.query('COMMIT');

    return res.json({
      success: true,
      message: `ABP SKU importado com sucesso! (${registros.length} registros para o(s) ano(s) ${anosDoArquivo.join(', ')})`,
      totalRegistros: registros.length,
      importadoEm: formatarDataHoraBR(new Date())
    });
  } catch (err) {
    await client.query('ROLLBACK').catch(() => {});
    console.error('Erro ao importar ABP SKU:', err);
    return res.status(500).json({
      success: false,
      message: `Erro ao importar ABP SKU: ${err.message}`
    });
  } finally {
    client.release();
  }
});

// Importar CMV.xlsx (substitui apenas o(s) ano(s) do arquivo, preservando os demais anos)
app.post('/api/importacoes/cmv', async (req, res) => {
  const { fileName, fileBase64 } = req.body || {};

  if (!fileBase64) {
    return res.status(400).json({
      success: false,
      message: 'Arquivo não enviado ou inválido.'
    });
  }

  const anoArquivo = extrairAnoDeNomeArquivo(fileName);
  const anoPadrao = anoArquivo || new Date().getFullYear();

  const client = await pool.connect();
  try {
    const linhas = lerLinhasExcel(fileBase64, 'CMV');

    const registros = linhas
      .map((row) => {
        const codigo = pegarValorLinha(row, 'CÓDIGO', 'CODIGO');
        const material = pegarValorLinha(row, 'MATERIAL');
        const marca = pegarValorLinha(row, 'MARCA');
        const emb = pegarValorLinha(row, 'EMB.', 'EMB');
        const sigla = pegarValorLinha(row, 'Sigla', 'SIGLA');
        const qtd = parseNumero(pegarValorLinha(row, 'QTD'), null);
        const ttvMedio = parseNumero(pegarValorLinha(row, 'TTV MÉDIO', 'TTV MEDIO'), null);
        const mkupPct = parseNumero(pegarValorLinha(row, 'MKUP %', 'MKUP'), null);
        const cmvNew = parseNumero(pegarValorLinha(row, 'CMV NEW'), null);
        const funcio = parseNumero(pegarValorLinha(row, 'FUNCIO'), null);
        const unidade = parseNumero(pegarValorLinha(row, 'UNIDADE'), null);
        const anoLinha = parseInteiro(pegarValorLinha(row, 'ANO', 'EXERCICIO', 'EXERCÍCIO'), null);
        const anoFinal = anoLinha || anoPadrao;

        if (!codigo && !material) return null;

        return {
          codigo: codigo !== null ? String(codigo).trim() : '',
          material: material !== null ? String(material).trim() : null,
          marca: marca !== null ? String(marca).trim() : null,
          emb: emb !== null ? String(emb).trim() : null,
          sigla: sigla !== null ? String(sigla).trim() : null,
          qtd,
          ttv_medio: ttvMedio,
          mkup_pct: mkupPct,
          cmv_new: cmvNew,
          funcio,
          unidade,
          ano: anoFinal
        };
      })
      .filter((item) => item && item.codigo);

    const anosDoArquivo = Array.from(
      new Set(registros.map((r) => r.ano).filter((a) => Number.isInteger(a)))
    );

    await client.query('BEGIN');

    if (anosDoArquivo.length > 0) {
      await client.query(
        `DELETE FROM public.cmv WHERE ano = ANY($1::int[])`,
        [anosDoArquivo]
      );
    }

    const insertSql = `
      INSERT INTO public.cmv (
        codigo, material, marca, emb, sigla,
        qtd, ttv_medio, mkup_pct, cmv_new, funcio, unidade, ano
      ) VALUES (
        $1, $2, $3, $4, $5,
        $6, $7, $8, $9, $10, $11, $12
      )
    `;

    for (const r of registros) {
      await client.query(insertSql, [
        r.codigo,
        r.material,
        r.marca,
        r.emb,
        r.sigla,
        r.qtd,
        r.ttv_medio,
        r.mkup_pct,
        r.cmv_new,
        r.funcio,
        r.unidade,
        r.ano
      ]);
    }

    await registrarLogImportacao(client, 'cmv', fileName || 'CMV.xlsx', registros.length);
    await client.query('COMMIT');

    return res.json({
      success: true,
      message: `CMV importado com sucesso! (${registros.length} registros para o(s) ano(s) ${anosDoArquivo.join(', ')})`,
      totalRegistros: registros.length,
      importadoEm: formatarDataHoraBR(new Date())
    });
  } catch (err) {
    await client.query('ROLLBACK').catch(() => {});
    console.error('Erro ao importar CMV:', err);
    return res.status(500).json({
      success: false,
      message: `Erro ao importar CMV: ${err.message}`
    });
  } finally {
    client.release();
  }
});

// Listar usuários do banco (sem expor senha)
app.get('/api/usuarios', async (req, res) => {
  try {
    const result = await pool.query(
      `SELECT id, nome, email, perfil, status
       FROM public.usuarios
       ORDER BY id ASC`
    );

    return res.json({
      success: true,
      usuarios: result.rows.map(sanitizarUsuarioPublico)
    });
  } catch (err) {
    console.error('Erro ao listar usuários no banco:', err);
    return res.status(500).json({
      success: false,
      message: 'Erro ao consultar usuários no banco de dados.'
    });
  }
});

// Cadastrar ou atualizar usuário no banco
app.post('/api/usuarios', async (req, res) => {
  const emailOriginal = String(req.body.emailOriginal || '').trim().toLowerCase();
  const nome = String(req.body.nome || '').trim();
  const email = String(req.body.email || '').trim().toLowerCase();
  const senha = String(req.body.senha || '');
  const perfil = String(req.body.perfil || '').trim();
  const status = String(req.body.status || 'Ativo').trim();

  if (!nome || !email || !perfil || !status) {
    return res.status(400).json({
      success: false,
      message: 'Informe Nome, Email, Perfil e Status.'
    });
  }

  if (!PERFIS_VALIDOS.includes(perfil)) {
    return res.status(400).json({
      success: false,
      message: 'Perfil inválido. Selecione Administrador, Analista, Diretor, Gerente ou Supervisor.'
    });
  }

  if (!STATUS_VALIDOS.includes(status)) {
    return res.status(400).json({
      success: false,
      message: 'Status inválido. Selecione Ativo ou Inativo.'
    });
  }

  try {
    if (emailOriginal) {
      const atualRes = await pool.query(
        `SELECT id, senha FROM public.usuarios WHERE LOWER(email) = $1`,
        [emailOriginal]
      );

      if (atualRes.rowCount === 0) {
        return res.status(404).json({
          success: false,
          message: 'Usuário original não encontrado para atualização.'
        });
      }

      const usuarioAtual = atualRes.rows[0];
      const conflitoRes = await pool.query(
        `SELECT id FROM public.usuarios WHERE LOWER(email) = $1 AND id <> $2`,
        [email, usuarioAtual.id]
      );

      if (conflitoRes.rowCount > 0) {
        return res.status(409).json({
          success: false,
          message: 'Já existe outro usuário cadastrado com este e-mail.'
        });
      }

      const senhaFinal = senha || usuarioAtual.senha;
      const updateRes = await pool.query(
        `UPDATE public.usuarios
         SET nome = $1,
             email = $2,
             senha = $3,
             perfil = $4,
             status = $5,
             atualizado_em = CURRENT_TIMESTAMP
         WHERE id = $6
         RETURNING id, nome, email, perfil, status`,
        [nome, email, senhaFinal, perfil, status, usuarioAtual.id]
      );

      return res.json({
        success: true,
        message: 'Usuário atualizado com sucesso!',
        usuario: sanitizarUsuarioPublico(updateRes.rows[0])
      });
    }

    if (!senha) {
      return res.status(400).json({
        success: false,
        message: 'Informe a senha para o novo usuário.'
      });
    }

    const existenteRes = await pool.query(
      `SELECT id FROM public.usuarios WHERE LOWER(email) = $1`,
      [email]
    );

    if (existenteRes.rowCount > 0) {
      const updateRes = await pool.query(
        `UPDATE public.usuarios
         SET nome = $1,
             senha = $2,
             perfil = $3,
             status = $4,
             atualizado_em = CURRENT_TIMESTAMP
         WHERE LOWER(email) = $5
         RETURNING id, nome, email, perfil, status`,
        [nome, senha, perfil, status, email]
      );

      return res.json({
        success: true,
        message: 'Usuário atualizado com sucesso!',
        usuario: sanitizarUsuarioPublico(updateRes.rows[0])
      });
    }

    const insertRes = await pool.query(
      `INSERT INTO public.usuarios (nome, email, senha, perfil, status)
       VALUES ($1, $2, $3, $4, $5)
       RETURNING id, nome, email, perfil, status`,
      [nome, email, senha, perfil, status]
    );

    return res.status(201).json({
      success: true,
      message: 'Usuário cadastrado com sucesso!',
      usuario: sanitizarUsuarioPublico(insertRes.rows[0])
    });
  } catch (err) {
    console.error('Erro ao salvar usuário no banco:', err);
    return res.status(500).json({
      success: false,
      message: 'Erro ao salvar usuário no banco de dados.'
    });
  }
});

// Listar registros de BM% cadastrados no banco
app.get('/api/bm-percentual', async (req, res) => {
  try {
    const result = await pool.query(`
      SELECT id, ano, mes, ow, rgb, atualizado_em
      FROM public.bm_percentual
      ORDER BY
        ano DESC,
        CASE UPPER(TRIM(mes))
          WHEN 'JAN' THEN 1
          WHEN 'FEV' THEN 2
          WHEN 'MAR' THEN 3
          WHEN 'ABR' THEN 4
          WHEN 'MAI' THEN 5
          WHEN 'JUN' THEN 6
          WHEN 'JUL' THEN 7
          WHEN 'AGO' THEN 8
          WHEN 'SET' THEN 9
          WHEN 'OUT' THEN 10
          WHEN 'NOV' THEN 11
          WHEN 'DEZ' THEN 12
          ELSE 99
        END ASC
    `);

    const registros = result.rows.map((r) => ({
      id: r.id,
      ano: Number(r.ano),
      mes: r.mes,
      ow: Number(r.ow || 0),
      rgb: Number(r.rgb || 0),
      atualizadoEm: formatarDataHoraBR(r.atualizado_em)
    }));

    return res.json({ success: true, registros });
  } catch (err) {
    console.error('Erro ao listar BM% no banco:', err);
    return res.status(500).json({
      success: false,
      message: 'Erro ao consultar cadastros de BM% no banco de dados.'
    });
  }
});

// Cadastrar ou atualizar BM% para um ano e um ou mais meses
app.post('/api/bm-percentual', async (req, res) => {
  const ano = parseInteiro(req.body.ano, null);
  const mesesRaw = Array.isArray(req.body.meses) ? req.body.meses : [];
  const ow = parseNumero(req.body.ow, null);
  const rgb = parseNumero(req.body.rgb, null);

  if (!ano || ano < 2000 || ano > 2100) {
    return res.status(400).json({
      success: false,
      message: 'Informe uma referência de ano válida (ex.: 2026).'
    });
  }

  const mesesLimpos = Array.from(
    new Set(
      mesesRaw
        .map((m) => String(m || '').trim().toUpperCase())
        .filter((m) => MESES_BM_VALIDOS.includes(m))
    )
  );

  if (mesesLimpos.length === 0) {
    return res.status(400).json({
      success: false,
      message: 'Selecione pelo menos um mês.'
    });
  }

  if (ow === null || rgb === null) {
    return res.status(400).json({
      success: false,
      message: 'Informe valores numéricos válidos para OW e RGB.'
    });
  }

  const client = await pool.connect();
  try {
    await client.query('BEGIN');

    for (const mes of mesesLimpos) {
      await client.query(
        `INSERT INTO public.bm_percentual (ano, mes, ow, rgb, atualizado_em)
         VALUES ($1, $2, $3, $4, CURRENT_TIMESTAMP)
         ON CONFLICT (ano, mes)
         DO UPDATE SET
           ow = EXCLUDED.ow,
           rgb = EXCLUDED.rgb,
           atualizado_em = CURRENT_TIMESTAMP`,
        [ano, mes, ow, rgb]
      );
    }

    await client.query('COMMIT');

    return res.json({
      success: true,
      message: `BM% salvo com sucesso para ${ano} (${mesesLimpos.join(', ')})!`
    });
  } catch (err) {
    await client.query('ROLLBACK').catch(() => {});
    console.error('Erro ao salvar BM% no banco:', err);
    return res.status(500).json({
      success: false,
      message: `Erro ao salvar BM% no banco de dados: ${err.message}`
    });
  } finally {
    client.release();
  }
});

// Excluir um registro de BM%
app.delete('/api/bm-percentual/:id', async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    return res.status(400).json({
      success: false,
      message: 'ID inválido para exclusão.'
    });
  }

  try {
    await pool.query(`DELETE FROM public.bm_percentual WHERE id = $1`, [id]);
    return res.json({
      success: true,
      message: 'Registro de BM% excluído com sucesso.'
    });
  } catch (err) {
    console.error('Erro ao excluir BM%:', err);
    return res.status(500).json({
      success: false,
      message: 'Erro ao excluir registro de BM%.'
    });
  }
});

// Rota de autenticação consultando public.usuarios
app.post('/api/login', async (req, res) => {
  const email = String(req.body.email || '').trim().toLowerCase();
  const password = String(req.body.password || '');

  if (!email || !password) {
    return res.status(400).json({
      success: false,
      message: 'Informe o e-mail e a senha.'
    });
  }

  try {
    const result = await pool.query(
      `SELECT id, nome, email, senha, perfil, status
       FROM public.usuarios
       WHERE LOWER(email) = $1
       LIMIT 1`,
      [email]
    );

    if (result.rowCount === 0) {
      return res.status(401).json({
        success: false,
        message: 'E-mail ou senha inválidos.'
      });
    }

    const usuarioEncontrado = result.rows[0];
    if (usuarioEncontrado.senha !== password) {
      return res.status(401).json({
        success: false,
        message: 'E-mail ou senha inválidos.'
      });
    }

    if (String(usuarioEncontrado.status || 'Ativo').toLowerCase() !== 'ativo') {
      return res.status(403).json({
        success: false,
        message: 'Usuário inativo. Procure o administrador do sistema.'
      });
    }

    return res.json({
      success: true,
      message: 'Login realizado com sucesso!',
      redirectTo: '/home.html',
      user: sanitizarUsuarioPublico(usuarioEncontrado)
    });
  } catch (err) {
    console.error('Erro ao autenticar usuário no banco:', err);
    return res.status(500).json({
      success: false,
      message: 'Erro ao consultar o banco de dados para autenticação.'
    });
  }
});

// Rota para solicitação de recuperação de senha (TrocaSenha.html): verifica no banco e envia e-mail com link para TrocaSenha2.html
app.post('/api/recover-password', async (req, res) => {
  const email = String(req.body.email || '').trim().toLowerCase();

  if (!email) {
    return res.status(400).json({
      success: false,
      message: 'Informe um e-mail válido.'
    });
  }

  try {
    const result = await pool.query(
      `SELECT id, nome, email, status FROM public.usuarios WHERE LOWER(email) = $1 LIMIT 1`,
      [email]
    );

    if (result.rowCount === 0) {
      return res.status(404).json({
        success: false,
        message: 'E-mail não encontrado na base de usuários.'
      });
    }

    const usuario = result.rows[0];
    const baseUrl = obterBaseUrlAplicacao(req);
    const linkRedefinicao = `${baseUrl}/Trocar_Senha/TrocaSenha2.html?email=${encodeURIComponent(usuario.email)}&origem=email`;

    await mailTransporter.sendMail({
      from: `"Plano ABP | MEGA GIRO" <${smtpConfig.auth.user}>`,
      to: usuario.email,
      subject: 'Redefinição de Senha - Plano ABP | MEGA GIRO',
      text:
        `Olá, ${usuario.nome || 'usuário'}!\n\n` +
        `Recebemos uma solicitação para redefinir a senha da sua conta no sistema Plano ABP.\n` +
        `Acesse o link abaixo para definir sua nova senha (o campo de e-mail já virá preenchido):\n` +
        `${linkRedefinicao}\n\n` +
        `Se você não solicitou essa alteração, desconsidere este e-mail.`,
      html: `
        <div style="font-family: Arial, sans-serif; color: #222; line-height: 1.5; max-width: 560px; margin: 0 auto;">
          <h2 style="color: #006633; margin-bottom: 12px;">Plano ABP | MEGA GIRO</h2>
          <p>Olá, <strong>${usuario.nome || 'usuário'}</strong>,</p>
          <p>Recebemos uma solicitação para redefinir a senha da sua conta no sistema <strong>Plano ABP</strong>.</p>
          <p style="margin: 24px 0;">
            <a href="${linkRedefinicao}"
               style="background-color: #006633; color: #ffffff; padding: 12px 22px; text-decoration: none; border-radius: 6px; font-weight: bold; display: inline-block;">
              Redefinir Senha
            </a>
          </p>
          <p style="font-size: 13px; color: #555;">
            Ou copie e cole este link no navegador:<br>
            <a href="${linkRedefinicao}" style="color: #006633;">${linkRedefinicao}</a>
          </p>
          <p style="font-size: 12px; color: #777; margin-top: 24px;">
            Se você não solicitou a redefinição de senha, ignore esta mensagem.
          </p>
        </div>
      `
    });

    return res.json({
      success: true,
      message: 'E-mail de redefinição enviado! Verifique sua caixa de entrada e clique no link para abrir a tela de nova senha.'
    });
  } catch (err) {
    console.error('Erro ao enviar e-mail de recuperação de senha:', err);
    return res.status(500).json({
      success: false,
      message: 'Não foi possível enviar o e-mail de recuperação. Verifique as configurações SMTP do servidor.'
    });
  }
});

// Rota para redefinição de senha (TrocaSenha2.html) atualizando no banco
app.post('/api/reset-password', async (req, res) => {
  const email = String(req.body.email || '').trim().toLowerCase();
  const newPassword = String(req.body.newPassword || '');

  if (!email) {
    return res.status(400).json({
      success: false,
      message: 'E-mail do usuário não informado.'
    });
  }

  if (!newPassword) {
    return res.status(400).json({
      success: false,
      message: 'Informe a nova senha.'
    });
  }

  try {
    const updateRes = await pool.query(
      `UPDATE public.usuarios
       SET senha = $1,
           atualizado_em = CURRENT_TIMESTAMP
       WHERE LOWER(email) = $2
       RETURNING id`,
      [newPassword, email]
    );

    if (updateRes.rowCount === 0) {
      return res.status(404).json({
        success: false,
        message: 'Usuário não encontrado para redefinição de senha.'
      });
    }

    return res.json({
      success: true,
      message: 'Senha alterada com sucesso! Redirecionando para o login...'
    });
  } catch (err) {
    console.error('Erro ao redefinir senha no banco:', err);
    return res.status(500).json({
      success: false,
      message: 'Erro ao atualizar a senha no banco de dados.'
    });
  }
});

function enviarArquivoSeExistir(res, caminhosCandidatos, msgErro) {
  const encontrado = caminhosCandidatos.find((p) => fs.existsSync(p));
  if (encontrado) {
    return res.sendFile(encontrado);
  }
  return res.status(404).send(msgErro);
}

app.get('/Password.html', (req, res) => {
  enviarArquivoSeExistir(
    res,
    [path.join(__dirname, 'Password.html'), path.join(__dirname, 'password.html')],
    'Arquivo Password.html não encontrado na raiz de Plano ABP.'
  );
});

app.get('/Trocar_Senha/TrocaSenha.html', (req, res) => {
  enviarArquivoSeExistir(
    res,
    [
      path.join(__dirname, 'Trocar_Senha', 'TrocaSenha.html'),
      path.join(__dirname, 'Trocar_Senha', 'trocasenha.html')
    ],
    'Arquivo TrocaSenha.html não encontrado na pasta Trocar_Senha.'
  );
});

app.get('/Trocar_Senha/TrocaSenha2.html', (req, res) => {
  enviarArquivoSeExistir(
    res,
    [
      path.join(__dirname, 'Trocar_Senha', 'TrocaSenha2.html'),
      path.join(__dirname, 'Trocar_Senha', 'trocasenha2.html')
    ],
    'Arquivo TrocaSenha2.html não encontrado na pasta Trocar_Senha.'
  );
});

// Fallback para index.html
app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'index.html'));
});

app.listen(PORT, () => {
  console.log(`Servidor Plano ABP rodando em http://localhost:${PORT}`);
});