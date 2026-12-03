# Guia Técnico SAP Basis — HTTPS / TLS para SAP ADT (`S4D` e `S4Q`)

Este documento descreve as alterações necessárias na infraestrutura SAP para habilitar comunicação **HTTPS com validação estrita de certificados** (`verify_ssl=True`, sem `verify=False`) para os serviços **ABAP Development Tools (ADT)** em `/sap/bc/adt`.

---

## 1. Diagnóstico Atual (Comprovado em `03.12.2026`)

| Sistema | Host / IP | Porta HTTPS | Certificado Atual | Validade | `subjectAltName` (SAN) | Estado TLS |
| :--- | :--- | :---: | :--- | :--- | :---: | :--- |
| **`S4D` (DEV)** | `sjsaps4hapd01.salsajeans.corp` (`172.19.66.4`) | `44300` | Self-signed (`O=SAP Trust Community`, `OU=SAP Web AS`) | `2025-03-06` → `2038-01-01` | **Ausente (`None`)** | Falha (`CERTIFICATE_VERIFY_FAILED`) |
| **`S4Q` (QAD)** | `sjsaps4hapq01.salsajeans.corp` (`172.19.66.22`) | `44300` | Self-signed (`O=SAP Trust Community`, `OU=SAP Web AS`) | `2025-03-06` → `2038-01-01` | **Ausente (`None`)** | Falha (`CERTIFICATE_VERIFY_FAILED`) |

> **Nota técnica:** Python 3.12 / OpenSSL exige que o certificado seja assinado por uma CA confiável **e** contenha a extensão `subjectAltName` (SAN) correspondente ao hostname/IP utilizado.

---

## 2. Certificados Necessários (CA Interna Corporativa)

Emitir 1 certificado SSL Server por ambiente, assinado pela **CA interna corporativa da Salsa**:

### Para `S4D` (DEV)
- **Common Name (CN):** `sjsaps4hapd01.salsajeans.corp`
- **Subject Alternative Names (SAN) obrigatórios:**
  - `DNS:sjsaps4hapd01.salsajeans.corp`
  - `IP:172.19.66.4`
- **Extended Key Usage:** `Server Authentication (1.3.6.1.5.5.7.3.1)`

### Para `S4Q` (QAD)
- **Common Name (CN):** `sjsaps4hapq01.salsajeans.corp`
- **Subject Alternative Names (SAN) obrigatórios:**
  - `DNS:sjsaps4hapq01.salsajeans.corp`
  - `IP:172.19.66.22`
- **Extended Key Usage:** `Server Authentication (1.3.6.1.5.5.7.3.1)`

---

## 3. Procedimento na Transação `STRUST` (Equipa SAP Basis)

1. Aceder à transação **`STRUST`** em `S4D` (e repetir em `S4Q`).
2. Abrir o PSE **`SSL server Standard`**.
3. Gerar o pedido de certificado (**Create Certificate Request / CSR**) com o CN e os SANs listados acima.
4. Submeter o CSR à **CA interna corporativa** e obter a resposta assinada (incluindo cadeia intermediária/raiz).
5. Importar a resposta na `STRUST` (**Import Cert. Response**) e adicionar o certificado da CA raiz na lista de certificados confiáveis, se aplicável.
6. Gravar e reiniciar o ICM (transação `SMICM` → *Administration → ICM → Restart → Yes*) fora de horário crítico, se necessário para recarregar o PSE.
7. Confirmar que o DNS interno resolve `sjsaps4hapq01.salsajeans.corp` a partir da rede de estações de trabalho (atualmente `sjsaps4hapq01.salsajeans.corp:8000` apresentou timeout enquanto `172.19.66.22:8000` respondeu).

---

## 4. Exportação do Certificado Raiz e Configuração Local (`SAP_ADT_CA_BUNDLE`)

1. Exportar o certificado raiz (e eventuais CAs intermediárias) da CA interna em formato **Base64 PEM** (ex.: `salsa_internal_ca.pem`).
2. Colocar o ficheiro num caminho local protegido (fora do Git) e configurar em `C:\workspace\SapScript\.env`:

```env
SAP_DEV_ADT_SCHEME=https
SAP_DEV_ADT_PORT=44300
SAP_DEV_ADT_HOST=sjsaps4hapd01.salsajeans.corp
SAP_QAD_ADT_SCHEME=https
SAP_QAD_ADT_PORT=44300
SAP_QAD_ADT_HOST=sjsaps4hapq01.salsajeans.corp
SAP_ADT_CA_BUNDLE=C:\certs\salsa_internal_ca.pem
SAP_ADT_VERIFY_SSL=true
```

---

## 5. Validação de Conectividade TLS (Após Intervenção Basis)

Executar em modo 100% leitura:

```cmd
cd /d C:\workspace\SapScript
.venv\Scripts\python.exe -m sap_debug doctor --system DEV --adt-scheme https --adt-port 44300
.venv\Scripts\python.exe -m sap_debug doctor --system QAD --adt-scheme https --adt-port 44300
```

**Critério de sucesso:** `"adt_reachable": true`, `"http_status": 200` e `"ssl_verified": true`.

---

## 6. Utilizador SAP Técnico Exclusivo para Debugging (Recomendação Arquitetura A)

Para eliminar definitivamente o risco de sobrescrita de breakpoints de consultores humanos em `SAP_BASIS 758` (`syncScope mode="full"` em `debuggingMode="user"`), recomenda-se à equipa Basis criar um **utilizador SAP técnico dedicado** em DEV e QAD (ex.: `Z_AIDBG_DEV` / `Z_AIDBG_QAD`):
- **Tipo de utilizador:** `Dialog` ou `System` conforme política interna para ADT/RFC (nunca partilhado com consultores humanos).
- **Autorizações mínimas:** `S_RFC` (read-only + funções de teste), `S_ADT_RES` (`/sap/bc/adt/debugger/*`, `/sap/bc/adt/discovery`, `/sap/bc/adt/programs/*`, `/sap/bc/adt/functions/*`, `/sap/bc/adt/oo/classes/*`), `S_DEVELOP` (`OBJTYPE = 'DEBUG'`, `ACTVT = '03'` — **sem `ACTVT = '02'`**, impedindo alteração de variáveis/código no próprio SAP!).
- **Proibido em PRD:** não criar este perfil de debugging em `S4P`.
