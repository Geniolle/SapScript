/*
 * cockpit.agent.js - escapeHtml e utilitarios, Agente Salsa IT (chat/PFCG/FI),
 * sidebar de tickets Jira, tooltips e o bootstrap (loadJobs -> switchView).
 * Depende de cockpit.core.js (loadJobs, renderQueue, consts do DOM, ...).
 */
    // Close menus when clicking outside
    document.addEventListener('click', function() {
        const allMenus = document.querySelectorAll('.job-options-menu');
        allMenus.forEach(menu => {
            menu.style.display = 'none';
        });
    });

    function escapeHtml(value) {
      return String(value)
        .replaceAll('&', '&amp;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;')
        .replaceAll('"', '&quot;')
        .replaceAll("'", '&#039;');
    }

    let asiChatHistory = [];
    let asiChatInitialized = false;
    let asiChatMockTimer = null;
    let asiChatMessageCounter = 0;
    let asiPfcgPollingTimer = null;
    let asiPfcgPollingInFlight = false;
    let asiSelectedActions = { '__root__': null };
    const ASI_DEFAULT_PLACEHOLDER = 'Escreva a sua mensagem...';
    const ASI_PFCG_PLACEHOLDER = 'Ex.: Z_AUTHORITY_LISTADEPRECOS';
    const ASI_PFCG_AWAITING_INPUT = 'pfcg_role_analysis_name';
    const ASI_PFCG_TCODE_INPUT = 'pfcg_transaction_code';
    const ASI_PFCG_TCODE_PATTERN = /^[A-Z0-9_/$+.\-]{1,40}$/;
    const ASI_PFCG_AUTHOBJ_INPUT = 'pfcg_auth_object';
    const ASI_PFCG_AUTHOBJ_PATTERN = /^[A-Z0-9_/]{1,40}$/;
    const ASI_PFCG_USER_INPUT = 'pfcg_username';
    const ASI_PFCG_USER_PATTERN = /^[A-Z0-9_.\-]{1,12}$/;
    const ASI_USER_SEARCH_INPUT = 'user_search_name';
    const ASI_PFCG_ROLE_SEARCH_INPUT = 'pfcg_role_search_pattern';
    const ASI_CUA_ADD_USER_INPUT = 'cua_add_user';
    const ASI_CUA_ADD_ROLE_INPUT = 'cua_add_role';
    const ASI_CUA_ADD_SUB_INPUT = 'cua_add_sub';
    const ASI_CUA_RM_USER_INPUT = 'cua_rm_user';
    const ASI_CUA_RM_ROLE_INPUT = 'cua_rm_role';
    const ASI_CUA_RM_SUB_INPUT = 'cua_rm_sub';
    const ASI_USER_PASSWORD_CHANGE_USER_INPUT = 'user_password_change_user';
    const ASI_USER_UNLOCK_USER_INPUT = 'user_unlock_user';
    const ASI_USER_SEARCH_INPUT_NAME = 'user_search_input_name';
    const ASI_USER_SEARCH_INPUT_EMAIL = 'user_search_input_email';
    const ASI_USER_SEARCH_INPUT_DIRECT = 'user_search_input_direct';
    const ASI_PROJETO_PERFIL_UTILIZADOR_INPUT = 'projeto_perfil_utilizador_input';
    const ASI_PROJETO_PERFIL_PESQUISA_TCODE_INPUT = 'projeto_perfil_pesquisa_tcode_input';
    const ASI_PROJETO_PERFIL_PESQUISA_USER_INPUT = 'projeto_perfil_pesquisa_user_input';
    const ASI_PROJETO_PERFIL_DEPTO_INPUT = 'projeto_perfil_depto_input';
    const ASI_PROJETO_PERFIL_SU53_USER_INPUT = 'projeto_perfil_su53_user_input';
    const ASI_PROJETO_PERFIL_SU53_DEPTO_INPUT = 'projeto_perfil_su53_depto_input';
    let asiProjetoPerfilDeptoForSu53 = false;
    let asiProjetoPerfilSu53Env = 'PRD';
    const ASI_CONFIG_SU53_USER_INPUT = 'config_su53_user_input';
    let asiConfigSu53Env = 'PRD';
    // Sistema SAP escolhido para os procedimentos PFCG (DEV/QAD/PRD/CUA).
    let asiPfcgSystem = 'PRD';
    let asiObycPollingTimer = null;
    let asiObycPollingInFlight = false;
    let asiObycMode = 'configurar';
    let asiObycAnalysisMode = '';
    let asiObycAnalysisTable = 'T030';
    // Modo de entrada escolhido no submenu "Configurar" ('' | 'criar' | 'alterar').
    let asiObycConfigureEntryMode = '';
    // Estados de "awaitingInput" do fluxo OBYC > Analisar > Individual (pedir
    // tabela/chaves via chat, em vez de window.prompt).
    const ASI_OBYC_ANALYSIS_TABLE_INPUT = 'obyc_analysis_table';
    const ASI_OBYC_ANALYSIS_TABLE_PLACEHOLDER = 'Ex.: T030';
    const ASI_OBYC_ANALYSIS_FILTERS_INPUT = 'obyc_analysis_filters';
    const ASI_OBYC_ANALYSIS_FILTERS_PLACEHOLDER = 'Ex.: KTOPL=YCOA; KTOSL=BSX';
    // Qual o menu de Configuracoes em curso ('perfil' | 'utilizador' | 'obyc-configurar' | 'obyc-analisar').
    let asiConfigContext = 'perfil';
    const ASI_PFCG_SYSTEM_ACTIONS = [
        { id: 'pfcg-system-dev', label: 'DEV', icon: 'analysis' },
        { id: 'pfcg-system-qad', label: 'QAD', icon: 'analysis' },
        { id: 'pfcg-system-prd', label: 'PRD', icon: 'analysis' },
        { id: 'pfcg-system-cua', label: 'CUA', icon: 'analysis' }
    ];
    const ASI_USER_SYSTEM_ACTIONS = ASI_PFCG_SYSTEM_ACTIONS.filter((action) => action.id !== 'pfcg-system-cua');
    const ASI_PFCG_POLL_INTERVAL_MS = 1000;
    const ASI_PFCG_POLL_TIMEOUT_MS = 60000;
    const ASI_PFCG_INVALID_MESSAGE = 'O nome do Perfil de Autorização contém caracteres inválidos.\nUtilize apenas letras, números, "_", "-", "/" ou ":".';
    const ASI_PFCG_ROLE_PATTERN = /^[A-Z0-9_/:-]+$/;

    // Estado do último resultado EXISTE de análise de função PFCG.
    // Mantido fora de asiConversationState para sobreviver a resets de navegação (ex.: "Voltar").
    let asiPfcgRoleState = null;
    let asiLastAnalyzedPfcgRole = '';
    let asiPfcgSubPollingTimer = null;
    let asiPfcgSubPollingInFlight = false;
    const ASI_PFCG_SUB_POLL_INTERVAL_MS = 1000;
    const ASI_PFCG_SUB_POLL_TIMEOUT_MS = 60000;
    let asiPfcgIndividualPollingTimer = null;
    let asiPfcgIndividualPollingInFlight = false;
    let asiPfcgTransportSearchPollingTimer = null;
    let asiPfcgTransportSearchPollingInFlight = false;
    let asiPfcgCreateExistsCheckTimer = null;
    let asiPfcgCreateExistsCheckInFlight = false;
    let asiUserCreatePollingTimer = null;
    let asiUserCreatePollingInFlight = false;

    const ASI_PFCG_ROLE_BACK_ACTION = { id: 'pfcg-role-back', label: '← Voltar', icon: 'analysis' };
    const ASI_PFCG_ROLE_ANALYZE_TRANSACTIONS_ACTION = { id: 'pfcg-role-analyze-transactions', label: 'Analisar por Transação', icon: 'analysis' };
    const ASI_PFCG_ROLE_ANALYZE_USERS_ACTION = { id: 'pfcg-role-analyze-users', label: 'Analisar por Utilizador', icon: 'user-plus' };
    const ASI_PFCG_ROLE_BACK_TO_CARD_ACTION = { id: 'pfcg-role-back-to-card', label: '← Voltar para função', icon: 'analysis' };
    const ASI_PFCG_ROLE_RESULT_ACTIONS = [
        ASI_PFCG_ROLE_BACK_ACTION,
        ASI_PFCG_ROLE_ANALYZE_TRANSACTIONS_ACTION,
        ASI_PFCG_ROLE_ANALYZE_USERS_ACTION
    ];
    // Opções de "O que deseja fazer com o Perfil de Autorização?" (filhas de
    // perfil-autorizacao no salsaAgentActions), para re-apresentar após um resultado.
    // Menu a re-apresentar depois de um resultado, conforme o contexto:
    // 'utilizador' -> "O que deseja analisar do utilizador?"; senao -> menu do Perfil.
    function asiPostResultMenu() {
        if (asiConfigContext === 'utilizador') {
            const uNode = asiFindQuickAction('utilizador', salsaAgentActions);
            const children = uNode && Array.isArray(uNode.children) ? uNode.children.slice() : [];
            children.sort((a, b) =>
                ((a && a.id === ASI_MAIN_MENU_ACTION.id) ? 1 : 0) - ((b && b.id === ASI_MAIN_MENU_ACTION.id) ? 1 : 0));
            return { actions: children, actionLevel: 2, parentActionId: 'utilizador', selectionGroupKey: 'utilizador' };
        }
        return { actions: asiPfcgRootMenuActions(), ...ASI_PFCG_ROOT_MENU_META };
    }

    function asiPfcgRootMenuActions() {
        const node = asiFindQuickAction('perfil-autorizacao', salsaAgentActions);
        const children = node && Array.isArray(node.children) ? node.children.slice() : [];
        // "Menu Inicial" e sempre a ultima opcao.
        children.sort((a, b) => {
            const am = a && a.id === ASI_MAIN_MENU_ACTION.id ? 1 : 0;
            const bm = b && b.id === ASI_MAIN_MENU_ACTION.id ? 1 : 0;
            return am - bm;
        });
        return children;
    }
    const ASI_PFCG_ROOT_MENU_META = {
        actionLevel: 2,
        parentActionId: 'perfil-autorizacao',
        selectionGroupKey: 'perfil-autorizacao'
    };
    const ASI_PFCG_INDIVIDUAL_ROLE_NAME_INPUT = 'pfcg_individual_role_name';
    const ASI_PFCG_COMPOSTA_ROLE_NAME_INPUT = 'pfcg_composta_role_name';
    const ASI_PFCG_COMPOSTA_DESCRIPTION_INPUT = 'pfcg_composta_description';
    const ASI_PFCG_COMPOSTA_CHILDREN_INPUT = 'pfcg_composta_children';
    const ASI_PFCG_INDIVIDUAL_ROLE_NAME_PLACEHOLDER = 'Ex.: Z_FI_CLIENTES';
    const ASI_PFCG_INDIVIDUAL_DESCRIPTION_INPUT = 'pfcg_individual_description';
    const ASI_PFCG_INDIVIDUAL_TCODES_INPUT = 'pfcg_individual_tcodes';
    const ASI_PFCG_INDIVIDUAL_DESCRIPTION_PLACEHOLDER = 'Ex.: Acesso a relatórios de vendas';
    const ASI_PFCG_INDIVIDUAL_TCODES_PLACEHOLDER = 'Ex.: FB01, VL03N';
    const ASI_PFCG_INDIVIDUAL_BACK_ACTION = { id: 'pfcg-create-individual-back', label: '← Voltar', icon: 'analysis' };
    const ASI_PFCG_INDIVIDUAL_CONFIRM_ACTION = { id: 'pfcg-create-individual-confirm', label: 'Confirmar criação', icon: 'shield-plus' };
    // Criar Utilizador individual (cua-add-individual > user-individual-create), via RFC.
    // Nome/apelido/email vêm sempre de RH (PA0002/PA0105, PRD) por PERNR; username = "S" + PERNR.
    const ASI_USER_CREATE_PERNR_INPUT = 'user_create_pernr';
    const ASI_USER_CREATE_ROLES_INPUT = 'user_create_roles';
    const ASI_USER_CREATE_COPY_USER_INPUT = 'user_create_copy_user';
    const ASI_USER_CREATE_BACK_ACTION = { id: 'user-create-back', label: '← Voltar', icon: 'analysis' };
    const ASI_USER_CREATE_CONFIRM_ACTION = { id: 'user-create-confirm', label: 'Confirmar criação', icon: 'shield-plus' };
    const ASI_USER_CREATE_MODE_INDIVIDUAL_ACTION = { id: 'user-create-mode-individual', label: 'Individual (indicar funções)', icon: 'shield-plus' };
    const ASI_USER_CREATE_MODE_COPY_ACTION = { id: 'user-create-mode-copy', label: 'Por cópia de utilizador', icon: 'analysis' };
    const ASI_PFCG_TRANSPORT_CREATE_DESCRIPTION_INPUT = 'pfcg_transport_create_description';
    const ASI_PFCG_TRANSPORT_LOCAL_ACTION = { id: 'pfcg-transport-local', label: 'Sem transporte (Local)', icon: 'analysis' };
    const ASI_PFCG_TRANSPORT_CREATE_ACTION = { id: 'pfcg-transport-create', label: 'Criar nova Request', icon: 'shield-plus' };
    const ASI_PFCG_TRANSPORT_EXISTING_ACTION = { id: 'pfcg-transport-existing', label: 'Usar Request existente', icon: 'analysis' };
    const ASI_PFCG_TRANSPORT_BACK_ACTION = { id: 'pfcg-transport-back', label: '← Voltar', icon: 'analysis' };
    const ASI_PFCG_DELETE_ROLE_NAME_INPUT = 'pfcg_delete_role_name';
    const ASI_PFCG_DELETE_ROLE_NAME_PLACEHOLDER = 'Ex.: Z_FI_CLIENTES';
    const ASI_PFCG_DELETE_TRANSPORT_CREATE_DESCRIPTION_INPUT = 'pfcg_delete_transport_create_description';
    const ASI_PFCG_DELETE_BACK_ACTION = { id: 'pfcg-delete-individual-back', label: '← Voltar', icon: 'analysis' };
    const ASI_PFCG_DELETE_CONFIRM_ACTION = { id: 'pfcg-delete-individual-confirm', label: 'Confirmar eliminação', icon: 'trash' };
    const ASI_PFCG_DELETE_TRANSPORT_LOCAL_ACTION = { id: 'pfcg-delete-transport-local', label: 'Sem transporte (Local)', icon: 'analysis' };
    const ASI_PFCG_DELETE_TRANSPORT_CREATE_ACTION = { id: 'pfcg-delete-transport-create', label: 'Criar nova Request', icon: 'shield-plus' };
    const ASI_PFCG_DELETE_TRANSPORT_EXISTING_ACTION = { id: 'pfcg-delete-transport-existing', label: 'Usar Request existente', icon: 'analysis' };
    // Eliminação em massa (Eliminar Perfil > Pesquisar por Texto > marcar funções > Eliminar Funções).
    const ASI_PFCG_BULK_DELETE_TRANSPORT_CREATE_DESCRIPTION_INPUT = 'pfcg_bulk_delete_transport_create_description';
    const ASI_PFCG_DELETE_BULK_START_ACTION = { id: 'pfcg-delete-bulk-start', label: 'Eliminar Funções', icon: 'trash' };
    const ASI_PFCG_DELETE_BULK_BACK_ACTION = { id: 'pfcg-delete-bulk-back', label: '← Voltar', icon: 'analysis' };
    const ASI_PFCG_DELETE_BULK_CONFIRM_ACTION = { id: 'pfcg-delete-bulk-confirm', label: 'Confirmar eliminação', icon: 'trash' };
    const ASI_PFCG_DELETE_BULK_TRANSPORT_LOCAL_ACTION = { id: 'pfcg-delete-bulk-transport-local', label: 'Sem transporte (Local)', icon: 'analysis' };
    const ASI_PFCG_DELETE_BULK_TRANSPORT_CREATE_ACTION = { id: 'pfcg-delete-bulk-transport-create', label: 'Criar nova Request', icon: 'shield-plus' };
    const ASI_PFCG_DELETE_BULK_TRANSPORT_EXISTING_ACTION = { id: 'pfcg-delete-bulk-transport-existing', label: 'Usar Request existente', icon: 'analysis' };
    const ASI_PFCG_DYNAMIC_ACTION_IDS = new Set([
        'pfcg-role-back',
        'pfcg-role-back-to-card',
        'pfcg-role-analyze-transactions',
        'pfcg-role-analyze-users',
        'pfcg-create-individual-back',
        'pfcg-create-individual-confirm',
        'pfcg-transport-local',
        'pfcg-transport-create',
        'pfcg-transport-existing',
        'pfcg-transport-back',
        'pfcg-delete-individual-back',
        'pfcg-delete-individual-confirm',
        'pfcg-delete-transport-local',
        'pfcg-delete-transport-create',
        'pfcg-delete-transport-existing',
        'pfcg-delete-bulk-start',
        'pfcg-delete-bulk-back',
        'pfcg-delete-bulk-confirm',
        'pfcg-delete-bulk-transport-local',
        'pfcg-delete-bulk-transport-create',
        'pfcg-delete-bulk-transport-existing',
        'user-create-back',
        'user-create-confirm',
        'user-create-mode-individual',
        'user-create-mode-copy',
        'condicao-pagamento',
        'condicao-pagamento-pesquisar-intervalo',
        'condicao-pagamento-criar-copia',
        'condicao-pagamento-criar-individual',
        'otpm-cadeias-pesquisa',
        'otpm-select-excel',
        'otpm-upload-excel',
        'otpm-dry-run',
        'otpm-confirm-create',
        'otpm-voltar'
    ]);

    function asiDefaultConversationState() {
        return {
            processo: '',
            subprocesso: '',
            actionId: '',
            mode: '',
            selectedFiEnvironment: '',
            selectedFiBranch: '',
            selectedFiWorkflow: '',
            lastFiDocumentNumber: '',
            lastFiDocumentEnvironment: '',
            lastFiDocumentBranch: '',
            lastFiDocumentWorkflow: '',
            lastF110ProposalPayload: null,
            lastF110ProposalResult: null,
            obycExcelPreviewJobId: '',
            obycExcelValidationJobId: '',
            obycExcelFileName: '',
            obycExcelSheetName: '',
            obycExcelHeaders: [],
            obycExcelRows: [],
            obycExcelRowCount: 0,
            otpmEnvironment: 'DEV',
            otpmSelectionId: '',
            otpmExcelFileName: '',
            otpmExcelPath: '',
            otpmValidationResult: null,
            otpmDryRunResult: null,
            otpmValidateJobId: '',
            otpmDryRunJobId: '',
            otpmExecuteJobId: '',
            awaitingInput: '',
            pendingJobId: '',
            pendingRoleName: '',
            pendingMessageId: '',
            lastPfcgRoleName: '',
            pendingExcelSelectionJobId: '',
            pendingExcelAnalyzeJobId: '',
            pendingExcelMessageId: '',
            pendingExcelFileName: '',
            pfcgCreateRoleName: '',
            pfcgCreateDescription: '',
            pfcgCreateTcodes: [],
            pfcgCreateTransportMode: '',
            pfcgCreateTransportRequestNumber: '',
            pfcgCreateTransportRequestDescription: '',
            pfcgCreatePreviewJobId: '',
            pfcgCreateMessageId: '',
            pfcgDeleteRoleName: '',
            pfcgDeleteTransportMode: '',
            pfcgDeleteTransportRequestNumber: '',
            pfcgDeleteTransportRequestDescription: '',
            pfcgDeletePreviewJobId: '',
            pfcgDeleteBulkRoleNames: [],
            pfcgDeleteBulkTransportMode: '',
            pfcgDeleteBulkTransportRequestNumber: '',
            pfcgDeleteBulkTransportRequestDescription: '',
            pfcgDeleteBulkPreviewJobId: '',
            pfcgDeleteBulkResultMessageId: '',
            userCreatePernr: '',
            userCreateUsername: '',
            userCreateFirstName: '',
            userCreateLastName: '',
            userCreateEmail: '',
            userCreateRoles: [],
            userCreateDepartment: '',
            userCreateFunction: '',
            userCreatePreviewJobId: '',
            userCreateMessageId: '',
            projetoPerfilPendingTcode: '',
            projetoPerfilPendingDepto: '',
            isBusy: false
        };
    }

    function asiNormalizeFiBranch(branch) {
        const value = String(branch || '').trim().toLowerCase();
        if (value === 'fornecedor' || value === 'vendor') return 'fornecedor';
        if (value === 'razao' || value === 'razão' || value === 'gl') return 'razao';
        return 'cliente';
    }

    // asiGetFiActionContext: definicao unica mais abaixo (antes de asiBuildFiDefaultPayload).
    // A copia identica que existia aqui foi removida na Fase 1 da refatoracao.

    function asiBuildF110DefaultInfoAction(environment, branch) {
        const env = String(environment || 'QAD').trim().toUpperCase();
        const normalizedBranch = asiNormalizeFiBranch(branch);
        const branchLabel = normalizedBranch === 'fornecedor'
            ? 'Fornecedor'
            : normalizedBranch === 'razao'
                ? 'Razão'
                : 'Cliente';

        return {
            id: `testes-unitarios-executar-f110-${env.toLowerCase()}-default-${normalizedBranch}-info-default`,
            label: 'Default',
            icon: 'analysis',
            processo: 'Testes Unitários',
            environment: env,
            branch: normalizedBranch,
            mode: 'default',
            workflow: 'f110_default_document',
            prompt: `Usar informações Default para ${branchLabel}.`,
            children: []
        };
    }

    function asiBuildF110DefaultAccountAction(environment, branch) {
        const env = String(environment || 'QAD').trim().toUpperCase();
        const normalizedBranch = asiNormalizeFiBranch(branch);
        const branchLabel = normalizedBranch === 'fornecedor'
            ? 'Fornecedor'
            : normalizedBranch === 'razao'
                ? 'Razão'
                : 'Cliente';

        return {
            id: `testes-unitarios-executar-f110-${env.toLowerCase()}-default-${normalizedBranch}`,
            label: branchLabel,
            icon: 'analysis',
            processo: 'Testes Unitários',
            environment: env,
            branch: normalizedBranch,
            mode: 'default',
            prompt: `Quero validar um documento de ${branchLabel} no F110 em ${env}.`,
            workflow: 'f110_default_document',
            children: []
        };
    }

    function asiBuildF110DefaultChildren(environment) {
        const env = String(environment || 'QAD').trim().toUpperCase();
        return [
            {
                id: `testes-unitarios-executar-f110-${env.toLowerCase()}-default`,
                label: 'Execução Default',
                icon: 'analysis',
                processo: 'Testes Unitários',
                environment: env,
                mode: 'default',
                prompt: `Quero executar o F110 em ${env} com a execução Default.`,
                followupText: 'Escolha o tipo de conta para validar:',
                followupActionsSource: 'children',
                children: [
                    asiBuildF110DefaultAccountAction(env, 'cliente'),
                    asiBuildF110DefaultAccountAction(env, 'fornecedor'),
                    asiBuildF110DefaultAccountAction(env, 'razao')
                ]
            },
            {
                id: `testes-unitarios-executar-f110-${env.toLowerCase()}-manual`,
                label: 'Execução Manual',
                icon: 'analysis',
                processo: 'Testes Unitários',
                environment: env,
                mode: 'manual',
                prompt: `Quero executar o F110 em ${env} com a execução Manual.`,
                children: []
            }
        ];
    }

    let asiConversationState = asiDefaultConversationState();
    // Declarado antes de salsaAgentActions porque este é espalhado (...) dentro do array.
    const ASI_MAIN_MENU_ACTION = {
        id: '__asi-main-menu__',
        label: 'Menu Inicial',
        icon: 'analysis'
    };
    function asiBuildGlAccountEnvironmentAction(environment) {
        const env = String(environment).toUpperCase();
        return {
            id: `gl-account-${env.toLowerCase()}`,
            label: env,
            icon: 'settings',
            prompt: `Quero trabalhar com Conta Razão em ${env}.`,
            followupText: 'Escolha a operação:',
            followupActionsSource: 'children',
            children: [{
                id: `gl-account-${env.toLowerCase()}-create`,
                label: 'Cria Conta',
                icon: 'shield-plus',
                prompt: `Quero criar uma Conta Razão em ${env}.`,
                followupText: 'Escolha o método de entrada:',
                followupActionsSource: 'children',
                children: [
                    { id: `gl-account-${env.toLowerCase()}-excel`, label: 'Ficheiro Excel', icon: 'upload', prompt: 'Criar por ficheiro Excel.', children: [] },
                    {
                        id: `gl-account-${env.toLowerCase()}-individual`, label: 'Individual', icon: 'shield-plus',
                        prompt: 'Criar Conta Razão individualmente.', followupText: 'Escolha o tipo de criação:', followupActionsSource: 'children',
                        children: [
                            { id: `gl-account-${env.toLowerCase()}-by-model`, label: 'Por modelo', icon: 'shield-plus', environment: env, prompt: 'Criar Conta Razão por modelo.', children: [] },
                            { id: `gl-account-${env.toLowerCase()}-new`, label: 'Nova Conta', icon: 'shield-plus', environment: env, prompt: 'Criar uma Conta Razão nova.', children: [] }
                        ]
                    },
                    { ...ASI_MAIN_MENU_ACTION, prompt: 'Quero voltar ao menu principal.' }
                ]
            }]
        };
    }
    const salsaAgentActions = [
        {
            id: 'configuracoes',
            label: 'Configurações',
            icon: 'settings',
            prompt: 'Quero ajuda com configurações SAP.',
            followupText: 'Escolha uma opção de Configurações:',
            followupActionsSource: 'children',
            children: [
                {
                    id: 'utilizador',
                    label: 'Utilizador',
                    icon: 'user-plus',
                    prompt: 'Quero analisar dados de um utilizador.',
                    followupText: 'Como deseja importar os utilizadores?',
                    followupActionsSource: 'children',
                    children: [
                        {
                            id: 'cua-add-excel',
                            label: 'Importar em Massa',
                            icon: 'upload',
                            prompt: 'Quero importar utilizadores em massa.',
                            children: []
                        },
                        {
                            id: 'cua-add-individual',
                            label: 'Individual',
                            icon: 'user-plus',
                            processo: 'Funções PFCG',
                            subprocesso: 'H. CUA_ADICIONAR.py',
                            prompt: 'Quero importar um utilizador individualmente.',
                            followupText: 'O que deseja fazer com o utilizador?',
                            followupActionsSource: 'children',
                            children: [
                                {
                                    id: 'user-individual-password',
                                    label: 'Alterar senha',
                                    icon: 'authorization',
                                    prompt: 'Quero alterar a senha de um utilizador.',
                                    children: []
                                },
                                {
                                    id: 'user-individual-unlock',
                                    label: 'Desbloquear user',
                                    icon: 'authorization',
                                    prompt: 'Quero desbloquear um utilizador.',
                                    children: []
                                },
                                {
                                    id: 'user-individual-personal-data',
                                    label: 'Alterar dados pessoais',
                                    icon: 'user-plus',
                                    prompt: 'Quero alterar os dados pessoais de um utilizador.',
                                    children: []
                                },
                                {
                                    id: 'user-individual-end-date',
                                    label: 'Data fim',
                                    icon: 'calendar',
                                    prompt: 'Quero alterar a data fim de um utilizador.',
                                    children: []
                                },
                                {
                                    id: 'user-individual-create',
                                    label: 'Criar User',
                                    icon: 'user-plus',
                                    prompt: 'Quero criar um utilizador.',
                                    children: []
                                },
                                {
                                    id: 'user-individual-system',
                                    label: 'Sistema',
                                    icon: 'settings',
                                    prompt: 'Quero gerir o sistema de um utilizador.',
                                    followupText: 'O que deseja fazer com o sistema do utilizador?',
                                    followupActionsSource: 'children',
                                    children: [
                                        {
                                            id: 'user-individual-system-assign',
                                            label: 'Atribuir',
                                            icon: 'user-plus',
                                            prompt: 'Quero atribuir um sistema ao utilizador.',
                                            children: []
                                        },
                                        {
                                            id: 'user-individual-system-delete',
                                            label: 'Eliminar',
                                            icon: 'user-minus',
                                            prompt: 'Quero eliminar um sistema do utilizador.',
                                            children: []
                                        }
                                    ]
                                },
                                {
                                    id: 'user-individual-functions',
                                    label: 'Funções',
                                    icon: 'user-plus',
                                    prompt: 'Quero gerir as funções de um utilizador.',
                                    followupText: 'O que deseja fazer com as funções do utilizador?',
                                    followupActionsSource: 'children',
                                    children: [
                                        {
                                            id: 'user-individual-functions-assign',
                                            label: 'Atribuir',
                                            icon: 'user-plus',
                                            prompt: 'Quero atribuir funções ao utilizador.',
                                            children: []
                                        },
                                        {
                                            id: 'user-individual-functions-delete',
                                            label: 'Eliminar',
                                            icon: 'user-minus',
                                            prompt: 'Quero eliminar funções do utilizador.',
                                            children: []
                                        }
                                    ]
                                },
                                {
                                    id: 'user-individual-profile',
                                    label: 'Perfil',
                                    icon: 'authorization',
                                    prompt: 'Quero gerir o perfil de um utilizador.',
                                    followupText: 'O que deseja fazer com o perfil do utilizador?',
                                    followupActionsSource: 'children',
                                    children: [
                                        {
                                            id: 'user-individual-profile-assign',
                                            label: 'Atribuir',
                                            icon: 'user-plus',
                                            prompt: 'Quero atribuir um perfil ao utilizador.',
                                            children: []
                                        },
                                        {
                                            id: 'user-individual-profile-delete',
                                            label: 'Eliminar',
                                            icon: 'user-minus',
                                            prompt: 'Quero eliminar um perfil do utilizador.',
                                            children: []
                                        }
                                    ]
                                }
                            ]
                        }
                    ]
                },
                {
                    id: 'obyc',
                    label: 'OBYC',
                    icon: 'settings',
                    prompt: 'Quero trabalhar com a OBYC.',
                    followupText: 'O que deseja fazer em OBYC?',
                    children: [
                        {
                            id: 'obyc-configurar',
                            label: 'Configurar',
                            icon: 'settings',
                            processo: 'Configurações',
                            subprocesso: 'OBYC Configurar.py',
                            prompt: 'Quero configurar a OBYC.',
                            followupText: 'Em que sistema quer trabalhar?',
                            children: []
                        },
                        {
                            id: 'obyc-analisar',
                            label: 'Analisar',
                            icon: 'analysis',
                            processo: 'Configurações',
                            subprocesso: 'OBYC Analisar.py',
                            prompt: 'Quero analisar a OBYC.',
                            followupText: 'Em que sistema quer trabalhar?',
                            children: []
                        }
                    ]
                },
                {
                    id: 'condicao-pagamento',
                    label: 'Condição de pagamento',
                    icon: 'settings',
                    prompt: 'Quero trabalhar com Condição de pagamento.',
                    followupText: 'O que deseja fazer em Condição de pagamento?',
                    followupActionsSource: 'children',
                    children: [
                        {
                            id: 'condicao-pagamento-pesquisar-intervalo',
                            label: 'Pesquisa intervalo (RFC)',
                            icon: 'analysis',
                            prompt: 'Quero pesquisar o próximo código de condição de pagamento disponível via RFC.',
                            children: []
                        },
                        {
                            id: 'condicao-pagamento-criar-copia',
                            label: 'Criar por Cópia',
                            icon: 'copy',
                            prompt: 'Quero criar uma nova condição de pagamento por cópia.',
                            children: []
                        },
                        {
                            id: 'condicao-pagamento-criar-individual',
                            label: 'Criar Individualmente',
                            icon: 'shield-plus',
                            prompt: 'Quero criar uma condição de pagamento individualmente.',
                            children: []
                        }
                    ]
                },
                {
                    id: 'otpm-cadeias-pesquisa',
                    label: 'Cadeias de Pesquisa',
                    icon: 'settings',
                    prompt: 'Quero trabalhar com Cadeias de Pesquisa (OTPM).',
                    followupText: 'Escolha a operação de Cadeias de Pesquisa (OTPM):',
                    followupActionsSource: 'children',
                    children: []
                },
                {
                    id: 'gl-account',
                    label: 'Conta Razão',
                    icon: 'settings',
                    prompt: 'Quero trabalhar com Conta Razão.',
                    followupText: 'Qual o ambiente a ser trabalhado?',
                    followupActionsSource: 'children',
                    children: [
                        asiBuildGlAccountEnvironmentAction('DEV'),
                        asiBuildGlAccountEnvironmentAction('QAD'),
                        asiBuildGlAccountEnvironmentAction('PRD'),
                        { ...ASI_MAIN_MENU_ACTION, prompt: 'Quero voltar ao menu principal.' }
                    ]
                },
                {
                    id: 'perfil-autorizacao',
                    label: 'Perfil de Autorização',
                    icon: 'authorization',
                    prompt: 'Quero trabalhar com Perfil de Autorização.',
                    followupText: 'O que deseja fazer com o Perfil de Autorização?',
                    followupActionsSource: 'children',
                    children: [
                        {
                            id: 'pfcg-role-analyze',
                            label: 'Pesquisar',
                            icon: 'analysis',
                            processo: 'Funções PFCG',
                            subprocesso: 'A. PFCG_CREATE.py',
                            prompt: 'Quero analisar um Perfil de Autorização.',
                            followupText: 'O que deseja analisar?',
                            followupActionsSource: 'children',
                            children: [
                                {
                                    id: 'pfcg-role-analyze-funcao',
                                    label: 'Nome da Função',
                                    icon: 'analysis',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'A. PFCG_CREATE.py',
                                    prompt: 'Quero analisar a função.',
                                    followupText: 'Como deseja indicar o nome da função?',
                                    followupActionsSource: 'children',
                                    children: [
                                        {
                                            id: 'pfcg-role-analyze-funcao-excel',
                                            label: 'Ficheiro Excel',
                                            icon: 'upload',
                                            mode: 'select_excel',
                                            processo: 'Funções PFCG',
                                            subprocesso: 'A. PFCG_CREATE.py',
                                            prompt: 'Selecionar Excel',
                                            children: []
                                        },
                                        {
                                            id: 'pfcg-role-analyze-funcao-individual',
                                            label: 'Individual',
                                            icon: 'analysis',
                                            mode: 'analyze',
                                            processo: 'Funções PFCG',
                                            subprocesso: 'A. PFCG_CREATE.py',
                                            prompt: 'Quero indicar o nome da função individualmente.',
                                            children: []
                                        }
                                    ]
                                },
                                {
                                    id: 'pfcg-role-analyze-pesquisar',
                                    label: 'Pesquisar por Texto',
                                    icon: 'analysis',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'A. PFCG_CREATE.py',
                                    prompt: 'Quero pesquisar funções por nome aproximado.',
                                    followupText: 'Escreva o padrão a pesquisar, usando * como curinga (ex.: Z*EQUIPA*):',
                                    children: []
                                },
                                {
                                    id: 'pfcg-role-analyze-transacao',
                                    label: 'Transação',
                                    icon: 'analysis',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'A. PFCG_CREATE.py',
                                    prompt: 'Quero analisar por transação.',
                                    children: []
                                },
                                {
                                    id: 'pfcg-role-analyze-objeto',
                                    label: 'Objeto de autorização',
                                    icon: 'authorization',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'A. PFCG_CREATE.py',
                                    prompt: 'Quero analisar por objeto de autorização.',
                                    children: []
                                },
                                {
                                    id: 'pfcg-role-analyze-utilizador',
                                    label: 'Utilizador',
                                    icon: 'user-plus',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'A. PFCG_CREATE.py',
                                    prompt: 'Quero analisar por utilizador.',
                                    children: []
                                }
                            ]
                        },
                        {
                            id: 'pfcg-create',
                            label: 'Função Simples',
                            icon: 'shield-plus',
                            processo: 'Funções PFCG',
                            subprocesso: 'A. PFCG_CREATE.py',
                            prompt: 'Quero criar um Perfil de Autorização.',
                            followupText: 'Como deseja prosseguir?',
                            followupActionsSource: 'children',
                            children: [
                                {
                                    id: 'pfcg-create-execute',
                                    label: 'Preparar criação',
                                    icon: 'shield-plus',
                                    mode: 'prepare',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'A. PFCG_CREATE.py',
                                    prompt: 'Quero preparar a criação do Perfil de Autorização.',
                                    followupText: 'Para preparar a criação, selecione o ficheiro Excel com a configuração do Perfil de Autorização.',
                                    followupActionsSource: 'children',
                                    children: [
                                        {
                                            id: 'pfcg-create-select-excel',
                                            label: 'Selecionar Excel',
                                            icon: 'upload',
                                            mode: 'select_excel',
                                            processo: 'Funções PFCG',
                                            subprocesso: 'A. PFCG_CREATE.py',
                                            prompt: 'Selecionar Excel',
                                            followupText: '',
                                            children: []
                                        },
                                        {
                                            id: 'pfcg-create-individual',
                                            label: 'Criar Individualmente',
                                            icon: 'shield-plus',
                                            mode: 'create_individual',
                                            processo: 'Funções PFCG',
                                            subprocesso: 'A. PFCG_CREATE.py',
                                            prompt: 'Quero criar o Perfil de Autorização individualmente via RFC.',
                                            followupText: '',
                                            children: []
                                        }
                                    ]
                                }
                            ]
                        },
                        {
                            id: 'pfcg-composta',
                            label: 'Função Composta',
                            icon: 'layers',
                            processo: 'Funções PFCG',
                            subprocesso: 'D. PFCG_COMPOSTA.py',
                            prompt: 'Quero trabalhar com uma Função Composta.',
                            followupText: 'Como deseja prosseguir?',
                            followupActionsSource: 'children',
                            children: [
                                {
                                    id: 'pfcg-composta-analyze',
                                    label: 'Analisar',
                                    icon: 'analysis',
                                    mode: 'analyze',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'D. PFCG_COMPOSTA.py',
                                    prompt: 'Quero analisar a Função Composta.',
                                    followupText: 'Qual é o nome da Função Composta que deseja analisar em PRD?',
                                    children: []
                                },
                                {
                                    id: 'pfcg-composta-execute',
                                    label: 'Preparar criação',
                                    icon: 'shield-plus',
                                    mode: 'prepare',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'D. PFCG_COMPOSTA.py',
                                    prompt: 'Quero preparar a criação da Função Composta.',
                                    followupText: 'Para preparar a criação, selecione o ficheiro Excel com a configuração da Função Composta.',
                                    followupActionsSource: 'children',
                                    children: [
                                        {
                                            id: 'pfcg-composta-select-excel',
                                            label: 'Selecionar Excel',
                                            icon: 'upload',
                                            mode: 'select_excel',
                                            processo: 'Funções PFCG',
                                            subprocesso: 'D. PFCG_COMPOSTA.py',
                                            prompt: 'Selecionar Excel',
                                            followupText: '',
                                            children: []
                                        },
                                        {
                                            id: 'pfcg-composta-individual',
                                            label: 'Criar Individualmente',
                                            icon: 'shield-plus',
                                            mode: 'create_individual',
                                            processo: 'Funções PFCG',
                                            subprocesso: 'D. PFCG_COMPOSTA.py',
                                            prompt: 'Quero criar a Função Composta individualmente via RFC.',
                                            followupText: '',
                                            children: []
                                        }
                                    ]
                                }
                            ]
                        },
                        {
                            id: 'pfcg-delete',
                            label: 'Eliminar Perfil',
                            icon: 'trash',
                            processo: 'Funções PFCG',
                            subprocesso: 'B. PFCG_DELETE.py',
                            prompt: 'Quero eliminar um Perfil de Autorização.',
                            followupText: 'Como deseja prosseguir com a eliminação?',
                            followupActionsSource: 'children',
                            children: [
                                {
                                    id: 'pfcg-delete-select-excel',
                                    label: 'Selecionar Excel',
                                    icon: 'upload',
                                    mode: 'select_excel_delete',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'B. PFCG_DELETE.py',
                                    prompt: 'Selecionar Excel para eliminação em massa.',
                                    followupText: '',
                                    children: []
                                },
                                {
                                    id: 'pfcg-delete-individual',
                                    label: 'Eliminar Individualmente',
                                    icon: 'trash',
                                    mode: 'delete_individual',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'B. PFCG_DELETE.py',
                                    prompt: 'Quero eliminar o Perfil de Autorização individualmente via RFC.',
                                    followupText: '',
                                    children: []
                                },
                                {
                                    id: 'pfcg-delete-search-text',
                                    label: 'Pesquisar por Texto',
                                    icon: 'analysis',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'B. PFCG_DELETE.py',
                                    prompt: 'Quero pesquisar funções por nome aproximado.',
                                    followupText: 'Escreva o padrão a pesquisar, usando * como curinga (ex.: Z*EQUIPA*):',
                                    children: []
                                },
                                {
                                    id: 'pfcg-delete-search-name',
                                    label: 'Pesquisar por Nome',
                                    icon: 'analysis',
                                    mode: 'analyze',
                                    processo: 'Funções PFCG',
                                    subprocesso: 'B. PFCG_DELETE.py',
                                    prompt: 'Quero pesquisar a função pelo nome exato.',
                                    followupText: 'Qual é o nome do Perfil de Autorização que deseja pesquisar?',
                                    children: []
                                }
                            ]
                        },
                        {
                            id: 'pfcg-authority',
                            label: 'Atualizar Autorizações',
                            icon: 'shield-check',
                            processo: 'Funções PFCG',
                            subprocesso: 'C. PFCG_AUTHORITY.py',
                            prompt: 'Quero atualizar as autorizações de um perfil.',
                            followupText: 'Certo. Vamos preparar a atualização das autorizações do perfil.',
                            children: []
                        },
                        {
                            ...ASI_MAIN_MENU_ACTION,
                            prompt: 'Quero voltar ao menu principal.'
                        }
                    ]
                },
                {
                    id: 'config-su53',
                    label: 'SU53',
                    icon: 'shield',
                    prompt: 'Quero realizar diagnóstico SU53',
                    children: []
                }
            ]
        },
        {
            id: 'analise',
            label: 'Análise Geral',
            icon: 'analysis',
            prompt: 'Quero fazer uma análise geral.',
            children: []
        },
        {
            id: 'projeto',
            label: 'Projeto',
            icon: 'settings',
            prompt: 'Quero trabalhar com Projeto.',
            followupText: 'Escolha uma opção de Projeto:',
            followupActionsSource: 'children',
            children: [
                {
                    id: 'projeto-perfil-autorizacao',
                    label: 'Projeto Perfil de Autorização',
                    icon: 'authorization',
                    processo: 'Projeto Autorizações',
                    subprocesso: 'Projeto Perfil.py',
                    prompt: 'Quero trabalhar com Projeto Perfil de Autorização.',
                    followupText: 'Escolha uma opção de Projeto Perfil de Autorização:',
                    followupActionsSource: 'children',
                    children: [
                        {
                            id: 'projeto-perfil-execucao',
                            label: 'Execução',
                            icon: 'play',
                            description: 'Executar o Processo Completo',
                            prompt: 'Quero executar o processo completo de Projeto Perfil.',
                            children: []
                        },
                        {
                            id: 'projeto-perfil-departamento',
                            label: 'Departamento',
                            icon: 'folder',
                            description: 'Fluxo Departamental de Autorizações (Matrizes)',
                            prompt: 'Quero trabalhar com o fluxo departamental de autorizações.',
                            children: []
                        },
                        {
                            id: 'projeto-perfil-utilizador',
                            label: 'Utilizador',
                            icon: 'user',
                            description: 'Auditoria e Pesquisa Individual de Utilizador',
                            prompt: 'Quero auditar um utilizador do Projeto Perfil.',
                            children: []
                        },
                        {
                            id: 'projeto-perfil-pesquisa',
                            label: 'Pesquisa',
                            icon: 'search',
                            description: 'Pesquisar Transação do Projeto e Atribuir a Utilizador',
                            prompt: 'Quero pesquisar transação do projeto e atribuir a utilizador.',
                            children: []
                        },
                        {
                            id: 'projeto-perfil-corrigir',
                            label: 'Corrigir',
                            icon: 'refresh',
                            description: 'Corrigir Sincronização Posterior (Utilizadores Pendentes)',
                            prompt: 'Quero corrigir a sincronização posterior de utilizadores pendentes.',
                            children: []
                        },
                        {
                            id: 'projeto-perfil-su53',
                            label: 'SU53',
                            icon: 'shield-alert',
                            description: 'Diagnóstico SU53 via RFC e Atribuição de Funções',
                            prompt: 'Quero realizar diagnóstico SU53 via RFC.',
                            children: []
                        },
                        { ...ASI_MAIN_MENU_ACTION, prompt: 'Quero voltar ao menu principal.' }
                    ]
                },
                { ...ASI_MAIN_MENU_ACTION, prompt: 'Quero voltar ao menu principal.' }
            ]
        },
        {
            id: 'tickets',
            label: 'Tickets',
            icon: 'tickets',
            prompt: 'Quero consultar ou analisar tickets.',
            children: []
        },
        {
            id: 'testes-unitarios',
            label: 'Testes Unitários',
            icon: 'analysis',
            prompt: 'Quero ver os processos de testes unitários.',
            followupText: 'Escolha um processo de Testes Unitários:',
            followupActionsSource: 'children',
            children: [
                {
                    id: 'testes-unitarios-criar-documento-fi',
                    label: 'Criar Documento FI',
                    icon: 'analysis',
                    processo: 'Testes Unitários',
                    prompt: 'Quero abrir o processo de Criar Documento FI.',
                    followupText: 'Escolha o ambiente SAP:',
                    followupActionsSource: 'children',
                    children: [
                        {
                            id: 'testes-unitarios-criar-documento-fi-dev',
                            label: 'DEV',
                            icon: 'analysis',
                            processo: 'Testes Unitários',
                            environment: 'DEV',
                            prompt: 'Quero trabalhar no ambiente DEV.',
                            followupText: 'Escolha o tipo de documento FI (D/K/S):',
                            followupActionsSource: 'children',
                            children: [
                                {
                                    id: 'testes-unitarios-criar-documento-fi-dev-cliente',
                                    label: 'D',
                                    icon: 'analysis',
                                    processo: 'Testes Unitários',
                                    environment: 'DEV',
                                    subprocesso: 'A1. Criar Documento FI - Cliente.py',
                                    prompt: 'Quero criar um documento FI de Cliente.',
                                    children: []
                                },
                                {
                                    id: 'testes-unitarios-criar-documento-fi-dev-fornecedor',
                                    label: 'K',
                                    icon: 'analysis',
                                    processo: 'Testes Unitários',
                                    environment: 'DEV',
                                    subprocesso: 'A2. Criar Documento FI - Fornecedor.py',
                                    prompt: 'Quero criar um documento FI de Fornecedor.',
                                    children: []
                                },
                                {
                                    id: 'testes-unitarios-criar-documento-fi-dev-razao',
                                    label: 'S',
                                    icon: 'analysis',
                                    processo: 'Testes Unitários',
                                    environment: 'DEV',
                                    subprocesso: 'A3. Criar Documento FI - Razao.py',
                                    prompt: 'Quero criar um documento FI de Razão.',
                                    children: []
                                }
                            ]
                        },
                        {
                            id: 'testes-unitarios-criar-documento-fi-qad',
                            label: 'QAD',
                            icon: 'analysis',
                            processo: 'Testes Unitários',
                            environment: 'QAD',
                            prompt: 'Quero trabalhar no ambiente QAD.',
                            followupText: 'Escolha o tipo de conta para validar em QAD:',
                            followupActionsSource: 'children',
                            children: [
                                {
                                    id: 'testes-unitarios-criar-documento-fi-qad-cliente',
                                    label: 'Cliente',
                                    icon: 'analysis',
                                    processo: 'Testes Unitários',
                                    environment: 'QAD',
                                    prompt: 'Quero validar um documento de Cliente no ambiente QAD.',
                                    followupText: 'Escolha as informações de teste:',
                                    followupActionsSource: 'children',
                                    children: [
                                        {
                                            id: 'testes-unitarios-criar-documento-fi-qad-cliente-default',
                                            label: 'Default',
                                            icon: 'analysis',
                                            processo: 'Testes Unitários',
                                            environment: 'QAD',
                                            subprocesso: 'A1. Criar Documento FI - Cliente - QAD.py',
                                            mode: 'default',
                                            prompt: 'Usar informações Default.',
                                            children: []
                                        },
                                        {
                                            id: 'testes-unitarios-criar-documento-fi-qad-cliente-manual',
                                            label: 'Manual',
                                            icon: 'analysis',
                                            processo: 'Testes Unitários',
                                            environment: 'QAD',
                                            subprocesso: 'A1. Criar Documento FI - Cliente - QAD.py',
                                            mode: 'manual',
                                            prompt: 'Vou informar os campos manualmente.',
                                            children: []
                                        }
                                    ]
                                },
                                {
                                    id: 'testes-unitarios-criar-documento-fi-qad-fornecedor',
                                    label: 'Fornecedor',
                                    icon: 'analysis',
                                    processo: 'Testes Unitários',
                                    environment: 'QAD',
                                    prompt: 'Quero validar um documento de Fornecedor no ambiente QAD.',
                                    followupText: 'Escolha as informações de teste:',
                                    followupActionsSource: 'children',
                                    children: [
                                        {
                                            id: 'testes-unitarios-criar-documento-fi-qad-fornecedor-default',
                                            label: 'Default',
                                            icon: 'analysis',
                                            processo: 'Testes Unitários',
                                            environment: 'QAD',
                                            subprocesso: 'A2. Criar Documento FI - Fornecedor - QAD.py',
                                            mode: 'default',
                                            prompt: 'Usar informações Default.',
                                            children: []
                                        },
                                        {
                                            id: 'testes-unitarios-criar-documento-fi-qad-fornecedor-manual',
                                            label: 'Manual',
                                            icon: 'analysis',
                                            processo: 'Testes Unitários',
                                            environment: 'QAD',
                                            subprocesso: 'A2. Criar Documento FI - Fornecedor - QAD.py',
                                            mode: 'manual',
                                            prompt: 'Vou informar os campos manualmente.',
                                            children: []
                                        }
                                    ]
                                },
                                {
                                    id: 'testes-unitarios-criar-documento-fi-qad-razao',
                                    label: 'Razão',
                                    icon: 'analysis',
                                    processo: 'Testes Unitários',
                                    environment: 'QAD',
                                    prompt: 'Quero validar um documento de Razão no ambiente QAD.',
                                    followupText: 'Escolha as informações de teste:',
                                    followupActionsSource: 'children',
                                    children: [
                                        {
                                            id: 'testes-unitarios-criar-documento-fi-qad-razao-default',
                                            label: 'Default',
                                            icon: 'analysis',
                                            processo: 'Testes Unitários',
                                            environment: 'QAD',
                                            subprocesso: 'A3. Criar Documento FI - Razao - QAD.py',
                                            mode: 'default',
                                            prompt: 'Usar informações Default.',
                                            children: []
                                        },
                                        {
                                            id: 'testes-unitarios-criar-documento-fi-qad-razao-manual',
                                            label: 'Manual',
                                            icon: 'analysis',
                                            processo: 'Testes Unitários',
                                            environment: 'QAD',
                                            subprocesso: 'A3. Criar Documento FI - Razao - QAD.py',
                                            mode: 'manual',
                                            prompt: 'Vou informar os campos manualmente.',
                                            children: []
                                        }
                                    ]
                                }
                            ]
                        },
                        {
                            id: 'testes-unitarios-criar-documento-fi-prd',
                            label: 'PRD',
                            icon: 'analysis',
                            processo: 'Testes Unitários',
                            environment: 'PRD',
                            prompt: 'Quero trabalhar no ambiente PRD.',
                            followupText: 'Escolha o tipo de documento FI:',
                            followupActionsSource: 'children',
                            children: [
                                {
                                    id: 'testes-unitarios-criar-documento-fi-prd-cliente',
                                    label: 'Cliente',
                                    icon: 'analysis',
                                    processo: 'Testes Unitários',
                                    environment: 'PRD',
                                    subprocesso: 'A1. Criar Documento FI - Cliente.py',
                                    prompt: 'Quero criar um documento FI de Cliente.',
                                    children: []
                                },
                                {
                                    id: 'testes-unitarios-criar-documento-fi-prd-fornecedor',
                                    label: 'Fornecedor',
                                    icon: 'analysis',
                                    processo: 'Testes Unitários',
                                    environment: 'PRD',
                                    subprocesso: 'A2. Criar Documento FI - Fornecedor.py',
                                    prompt: 'Quero criar um documento FI de Fornecedor.',
                                    children: []
                                },
                                {
                                    id: 'testes-unitarios-criar-documento-fi-prd-razao',
                                    label: 'Razão',
                                    icon: 'analysis',
                                    processo: 'Testes Unitários',
                                    environment: 'PRD',
                                    subprocesso: 'A3. Criar Documento FI - Razao.py',
                                    prompt: 'Quero criar um documento FI de Razão.',
                                    children: []
                                }
                            ]
                        }
                    ]
                },
                {
                    id: 'testes-unitarios-executar-f110',
                    label: 'Executar F110',
                    icon: 'analysis',
                    processo: 'Testes Unitários',
                    prompt: 'Quero abrir o processo de Executar F110.',
                    followupText: 'Escolha o ambiente SAP:',
                    followupActionsSource: 'children',
                    children: [
                        {
                            id: 'testes-unitarios-executar-f110-dev',
                            label: 'DEV',
                            icon: 'analysis',
                            processo: 'Testes Unitários',
                            environment: 'DEV',
                            prompt: 'Quero executar o F110 no ambiente DEV.',
                            followupText: 'Escolha o tipo de execução:',
                            followupActionsSource: 'children',
                            children: asiBuildF110DefaultChildren('DEV')
                        },
                        {
                            id: 'testes-unitarios-executar-f110-qad',
                            label: 'QAD',
                            icon: 'analysis',
                            processo: 'Testes Unitários',
                            environment: 'QAD',
                            prompt: 'Quero executar o F110 no ambiente QAD.',
                            followupText: 'Escolha o tipo de execução:',
                            followupActionsSource: 'children',
                            children: asiBuildF110DefaultChildren('QAD')
                        },
                        {
                            id: 'testes-unitarios-executar-f110-prd',
                            label: 'PRD',
                            icon: 'analysis',
                            processo: 'Testes Unitários',
                            environment: 'PRD',
                            prompt: 'Quero executar o F110 no ambiente PRD.',
                            followupText: 'Escolha o tipo de execução:',
                            followupActionsSource: 'children',
                            children: asiBuildF110DefaultChildren('PRD')
                        }
                    ]
                }
            ]
        }
    ];

    function asiDefaultGreeting() {
        return 'Olá Clayton, em que posso ajudá-lo?';
    }

    function asiMockReply() {
        return 'Recebi a sua mensagem. Em breve esta área estará ligada ao motor do Agente Salsa IT.';
    }

    function asiQuickActionIcon(iconName) {
        const icons = {
            settings: `
                <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                    <path d="M9.6 3.25h4.8l.48 2.12c.4.13.78.29 1.15.48l1.94-1.03 3.39 3.39-1.03 1.94c.19.37.35.75.48 1.15l2.12.48v4.8l-2.12.48c-.13.4-.29.78-.48 1.15l1.03 1.94-3.39 3.39-1.94-1.03c-.37.19-.75.35-1.15.48l-.48 2.12H9.6l-.48-2.12a7.9 7.9 0 0 1-1.15-.48l-1.94 1.03-3.39-3.39 1.03-1.94a7.9 7.9 0 0 1-.48-1.15l-2.12-.48v-4.8l2.12-.48c.13-.4.29-.78.48-1.15L2.64 8.21l3.39-3.39 1.94 1.03c.37-.19.75-.35 1.15-.48L9.6 3.25Zm2.4 5.15a3.6 3.6 0 1 0 0 7.2 3.6 3.6 0 0 0 0-7.2Z" fill="currentColor"></path>
                </svg>
            `,
            analysis: `
                <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                    <path d="M10.2 4.25a5.95 5.95 0 1 1 0 11.9 5.95 5.95 0 0 1 0-11.9Zm0 1.9a4.05 4.05 0 1 0 0 8.1 4.05 4.05 0 0 0 0-8.1Zm7.56 9.97 4.01 4.01a1 1 0 0 1-1.42 1.41l-4-4v-.02l1.41-1.4Zm-8.85-6.1h2.05c.52 0 .95.42.95.95v2.2a.95.95 0 1 1-1.9 0v-1.25H8.91a.95.95 0 0 1 0-1.9Z" fill="currentColor"></path>
                </svg>
            `,
            tickets: `
                <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                    <path d="M5 5.25h14c.97 0 1.75.78 1.75 1.75v3.2c-1.26.18-2.22 1.27-2.22 2.58 0 1.31.96 2.4 2.22 2.58V18A1.75 1.75 0 0 1 19 19.75H5A1.75 1.75 0 0 1 3.25 18v-2.64c1.26-.18 2.22-1.27 2.22-2.58 0-1.31-.96-2.4-2.22-2.58V7c0-.97.78-1.75 1.75-1.75Zm5.15 2.9a.95.95 0 0 0 0 1.9h3.7a.95.95 0 1 0 0-1.9h-3.7Zm0 5.8a.95.95 0 0 0 0 1.9h3.1a.95.95 0 1 0 0-1.9h-3.1Z" fill="currentColor"></path>
                </svg>
            `,
            authorization: `
                <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                    <path d="M12 3.25l7 2.58v5.47c0 4.4-2.6 8.44-6.63 10.3L12 21.9l-.37-.16C7.6 19.88 5 15.84 5 11.3V5.83l7-2.58Zm0 2.03-5.1 1.88v4.14c0 3.53 2 6.76 5.1 8.42 3.1-1.66 5.1-4.89 5.1-8.42V7.16L12 5.28Zm-.9 4.12a.95.95 0 0 1 1.9 0v1.05h.45a1.8 1.8 0 0 1 1.8 1.8v2.4a1.8 1.8 0 0 1-1.8 1.8h-2.9a1.8 1.8 0 0 1-1.8-1.8v-2.4a1.8 1.8 0 0 1 1.8-1.8h.55V9.4Zm-.55 2.95v2h2.6v-2h-2.6Z" fill="currentColor"></path>
                </svg>
            `,
            'shield-plus': `
                <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                    <path d="M12 3.2 19 5.8v5.45c0 4.42-2.63 8.48-6.69 10.33L12 21.9l-.31-.13C7.63 19.92 5 15.86 5 11.25V5.8l7-2.6Zm0 2.03-5.08 1.89v4.13c0 3.54 2.02 6.78 5.08 8.43 3.06-1.65 5.08-4.89 5.08-8.43V7.12L12 5.23Zm-.95 3.87a.95.95 0 1 1 1.9 0v1.95h1.95a.95.95 0 1 1 0 1.9h-1.95v1.95a.95.95 0 1 1-1.9 0v-1.95H9.1a.95.95 0 1 1 0-1.9h1.95V9.1Z" fill="currentColor"></path>
                </svg>
            `,
            trash: `
                <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                    <path d="M9.1 3.75h5.8c.92 0 1.68.68 1.81 1.56l.09.59H20a.95.95 0 1 1 0 1.9h-.96l-.67 10.16a2.1 2.1 0 0 1-2.1 1.96H7.73a2.1 2.1 0 0 1-2.1-1.96L4.96 7.8H4a.95.95 0 1 1 0-1.9h3.2l.09-.59c.13-.88.89-1.56 1.81-1.56Zm.82 2.15-.02.01H14.1l-.02-.01-.05-.35h-4.08l-.05.35Zm-2.35 3.2a.85.85 0 0 1 .85.85v5.8a.85.85 0 1 1-1.7 0v-5.8a.85.85 0 0 1 .85-.85Zm4.43 0a.85.85 0 0 1 .85.85v5.8a.85.85 0 1 1-1.7 0v-5.8a.85.85 0 0 1 .85-.85Zm4.43 0a.85.85 0 0 1 .85.85v5.8a.85.85 0 1 1-1.7 0v-5.8a.85.85 0 0 1 .85-.85Z" fill="currentColor"></path>
                </svg>
            `,
            'shield-check': `
                <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                    <path d="M12 3.25l7 2.58v5.47c0 4.4-2.6 8.44-6.63 10.3L12 21.9l-.37-.16C7.6 19.88 5 15.84 5 11.3V5.83l7-2.58Zm0 2.03-5.1 1.88v4.14c0 3.53 2 6.76 5.1 8.42 3.1-1.66 5.1-4.89 5.1-8.42V7.16L12 5.28Zm3.4 4.92a.95.95 0 0 1 .12 1.34l-3.2 3.85a.95.95 0 0 1-1.42.07l-1.7-1.7a.95.95 0 0 1 1.34-1.34l.96.96 2.56-3.07a.95.95 0 0 1 1.34-.11Z" fill="currentColor"></path>
                </svg>
            `,
            layers: `
                <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                    <path d="M12 3.3 20.15 7.9a.9.9 0 0 1 0 1.57L12 14.07 3.85 9.47a.9.9 0 0 1 0-1.57L12 3.3Zm0 2.02L6.15 8.69 12 11.98l5.85-3.29L12 5.32Zm-8.15 7.2 7.72 4.34a.9.9 0 0 0 .86 0l7.72-4.34a.9.9 0 1 1 .88 1.57l-7.72 4.34a2.7 2.7 0 0 1-2.64 0l-7.72-4.34a.9.9 0 0 1 .9-1.57Zm0 4 7.72 4.34a.9.9 0 0 0 .86 0l7.72-4.34a.9.9 0 1 1 .88 1.57l-7.72 4.34a2.7 2.7 0 0 1-2.64 0l-7.72-4.34a.9.9 0 0 1 .9-1.57Z" fill="currentColor"></path>
                </svg>
            `,
            'user-plus': `
                <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                    <path d="M9 4.3a4.15 4.15 0 1 1 0 8.3 4.15 4.15 0 0 1 0-8.3Zm0 1.9a2.25 2.25 0 1 0 0 4.5 2.25 2.25 0 0 0 0-4.5Zm0 8.45c3.4 0 6.25 1.84 7.18 4.45a.95.95 0 1 1-1.79.64c-.63-1.76-2.73-3.19-5.39-3.19-2.67 0-4.76 1.43-5.39 3.19a.95.95 0 1 1-1.79-.64c.93-2.61 3.77-4.45 7.18-4.45Zm8.25-6.05a.95.95 0 0 1 .95.95v1.7h1.7a.95.95 0 1 1 0 1.9h-1.7v1.7a.95.95 0 1 1-1.9 0v-1.7h-1.7a.95.95 0 0 1 0-1.9h1.7v-1.7a.95.95 0 0 1 .95-.95Z" fill="currentColor"></path>
                </svg>
            `,
            calendar: `
                <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                    <path d="M7.1 3.8a.95.95 0 0 1 .95.95v.85h7.9v-.85a.95.95 0 1 1 1.9 0v.85h.45A2.7 2.7 0 0 1 21 8.3v9A2.7 2.7 0 0 1 18.3 20h-12A2.7 2.7 0 0 1 3.6 17.3v-9a2.7 2.7 0 0 1 2.7-2.7h.45v-.85a.95.95 0 0 1 .95-.95Zm11.3 5.45h-12.8v8.05c0 .44.36.8.8.8h12c.44 0 .8-.36.8-.8V9.25Zm-8.35 2.4h4.2a.95.95 0 1 1 0 1.9h-4.2a.95.95 0 0 1 0-1.9Z" fill="currentColor"></path>
                </svg>
            `,
            'user-minus': `
                <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                    <path d="M9 4.3a4.15 4.15 0 1 1 0 8.3 4.15 4.15 0 0 1 0-8.3Zm0 1.9a2.25 2.25 0 1 0 0 4.5 2.25 2.25 0 0 0 0-4.5Zm0 8.45c3.4 0 6.25 1.84 7.18 4.45a.95.95 0 1 1-1.79.64c-.63-1.76-2.73-3.19-5.39-3.19-2.67 0-4.76 1.43-5.39 3.19a.95.95 0 1 1-1.79-.64c.93-2.61 3.77-4.45 7.18-4.45Zm5.6-4.35h5.3a.95.95 0 0 1 0 1.9h-5.3a.95.95 0 1 1 0-1.9Z" fill="currentColor"></path>
                </svg>
            `
        };

        return icons[iconName] || icons.analysis;
    }

    function asiFindQuickAction(actionId, actions = salsaAgentActions) {
        for (const action of actions) {
            if (action.id === actionId) return action;
            if (action.children && action.children.length > 0) {
                const childMatch = asiFindQuickAction(actionId, action.children);
                if (childMatch) return childMatch;
            }
        }
        return null;
    }

    function asiFindActionPath(actionId, actions = salsaAgentActions, trail = []) {
        for (const action of actions) {
            const nextTrail = [...trail, action];
            if (action.id === actionId) return nextTrail;
            if (action.children && action.children.length > 0) {
                const childPath = asiFindActionPath(actionId, action.children, nextTrail);
                if (childPath) return childPath;
            }
        }
        return null;
    }

    // Constrói a "hierarquia percorrida" (ex.: Configurações>Perfil de Autorização>PRD)
    // a partir do caminho de opções já selecionado (asiSelectedActions), incluindo o
    // sistema (PRD/DEV/...) logo a seguir a "Perfil de Autorização"/"Utilizador", quando
    // já tiver sido escolhido nesse ponto da conversa.
    function asiBuildBreadcrumbTrail() {
        const parts = [];
        const visited = new Set();
        let currentId = asiSelectedActions['__root__'];
        while (currentId && !visited.has(currentId)) {
            visited.add(currentId);
            const node = asiFindQuickAction(currentId, salsaAgentActions);
            if (!node) break;
            parts.push(node.label);
            if ((currentId === 'perfil-autorizacao' || currentId === 'utilizador') && asiSelectedActions['__pfcg_system__']) {
                const sysNode = ASI_PFCG_SYSTEM_ACTIONS.find((a) => a.id === asiSelectedActions['__pfcg_system__']);
                if (sysNode) parts.push(sysNode.label);
            }
            currentId = asiSelectedActions[currentId];
        }
        return parts;
    }

    function asiCreateMessage(role, text, options = {}) {
        asiChatMessageCounter += 1;
        const breadcrumb = Array.isArray(options.breadcrumb)
            ? options.breadcrumb.slice()
            : (typeof options.breadcrumb === 'string' && options.breadcrumb.trim()
                ? [options.breadcrumb.trim()]
                : (role === 'assistant' ? asiBuildBreadcrumbTrail() : []));

        return {
            id: `asi-msg-${asiChatMessageCounter}`,
            role,
            text,
            breadcrumb,
            html: typeof options.html === 'string' ? options.html : '',
            belowBubbleHtml: typeof options.belowBubbleHtml === 'string' ? options.belowBubbleHtml : '',
            bubbleClassName: typeof options.bubbleClassName === 'string' ? options.bubbleClassName : '',
            isProcessing: Boolean(options.isProcessing),
            isThinkingOnly: Boolean(options.isThinkingOnly),
            isThinking: Boolean(options.isThinking),
            processingSteps: Array.isArray(options.processingSteps) ? options.processingSteps : [],
            actions: Array.isArray(options.actions) ? options.actions : [],
            actionLevel: Number(options.actionLevel || 0),
            parentActionId: options.parentActionId || '',
            selectionGroupKey: options.selectionGroupKey || (options.parentActionId || '__root__')
        };
    }

    function asiRenderQuickActionButtons(actions, level = 0, parentActionId = '', selectionGroupKey = '__root__') {
        if (!actions || actions.length === 0) return '';
        const isSubLevel = level > 0;

        return `
            <div class="agent-salsa-quick-actions ${isSubLevel ? 'agent-salsa-quick-actions-sub' : 'agent-salsa-quick-actions-root'}" role="group" aria-label="${isSubLevel ? 'Subopções do agente' : 'Ações rápidas do agente'}">
                ${actions.map(action => {
                    const isSelected = asiSelectedActions[selectionGroupKey] === action.id;
                    const selectedClass = isSelected ? ' selected' : '';
                    const subClass = isSubLevel ? ' agent-salsa-quick-action-sub' : '';

                    return `
                        <button
                            type="button"
                            class="agent-salsa-quick-action${subClass}${selectedClass}"
                            data-agent-action-id="${escapeHtml(action.id)}"
                            data-agent-action-level="${level}"
                            data-agent-parent-action-id="${escapeHtml(parentActionId)}"
                            data-agent-selection-group-key="${escapeHtml(selectionGroupKey)}"
                        >
                            <span class="agent-salsa-quick-action-icon">${asiQuickActionIcon(action.icon)}</span>
                            <span>${escapeHtml(action.label)}</span>
                        </button>
                    `;
                }).join('')}
            </div>
        `;
    }

    function asiRenderQuickActions() {
        return asiRenderQuickActionButtons(salsaAgentActions, 0, '', '__root__');
    }

    function asiPresentMainMenu() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiStopPfcgPolling();
        asiSelectedActions = { '__root__': null };
        asiConversationState = asiDefaultConversationState();
        asiChatHistory = [
            asiCreateMessage('assistant', asiDefaultGreeting(), {
                actions: salsaAgentActions,
                actionLevel: 0,
                selectionGroupKey: '__root__'
            })
        ];
        asiChatInitialized = true;
        asiRenderMessages();
        asiUpdateComposerState();
        const { input } = asiGetElements();
        if (input) input.focus();
    }

    function asiReturnToQuickActionMenu(actionId) {
        const action = asiFindQuickAction(actionId, salsaAgentActions);
        if (!action) return;

        const actionPath = asiFindActionPath(actionId, salsaAgentActions) || [action];
        const nextSelectedActions = { '__root__': null };

        if (actionPath.length > 0) {
            nextSelectedActions['__root__'] = actionPath[0].id;
            for (let i = 1; i < actionPath.length; i += 1) {
                nextSelectedActions[actionPath[i - 1].id] = actionPath[i].id;
            }
        }

        asiSelectedActions = nextSelectedActions;
        asiConversationState = asiDefaultConversationState();

        const actions = Array.isArray(action.children) ? [...action.children] : [];
        if (action.id === 'testes-unitarios') {
            actions.push(ASI_MAIN_MENU_ACTION);
        }

        asiAppendMessage(asiCreateMessage(
            'assistant',
            action.followupText || 'Como deseja prosseguir?',
            {
                actions,
                actionLevel: actionPath.length,
                parentActionId: action.id,
                selectionGroupKey: action.id
            }
        ));
        asiUpdateComposerState();
    }

    function asiGetElements() {
        return {
            messages: document.getElementById('agent-salsa-it-messages'),
            input: document.getElementById('agent-salsa-it-input'),
            send: document.getElementById('agent-salsa-it-send'),
            context: document.getElementById('agent-salsa-fi-context')
        };
    }

    function asiStopPfcgPolling() {
        if (asiPfcgPollingTimer) {
            clearInterval(asiPfcgPollingTimer);
            asiPfcgPollingTimer = null;
        }
        asiPfcgPollingInFlight = false;
    }

    function asiGetComposerPlaceholder() {
        if (asiConversationState.awaitingInput === ASI_PFCG_AWAITING_INPUT) {
            return ASI_PFCG_PLACEHOLDER;
        }
        if (asiConversationState.awaitingInput === ASI_PFCG_COMPOSTA_ROLE_NAME_INPUT) {
            const normalizedRoleName = asiNormalizePfcgRoleName(rawMessage);
            if (!normalizedRoleName) {
                asiAppendMessage(asiCreateMessage('assistant', 'Envie o Nome da Função Composta que vamos criar'));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_COMPOSTA_ROLE_NAME_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            if (normalizedRoleName.length > 30) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    `O nome da Função Composta não pode ultrapassar o tamanho máximo de 30 caracteres (tem ${normalizedRoleName.length} caracteres).\nPor favor, corrija o nome e envie novamente.`
                ));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_COMPOSTA_ROLE_NAME_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            if (!asiIsValidPfcgRoleName(normalizedRoleName)) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    'O nome da Função Composta contém caracteres inválidos.\nUtilize apenas letras, números, "_", "-", "/" ou ":".\nPor favor, corrija o nome e envie novamente.'
                ));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_COMPOSTA_ROLE_NAME_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgCreateRoleName: normalizedRoleName,
                pfcgCreateDescription: '',
                awaitingInput: ASI_PFCG_COMPOSTA_DESCRIPTION_INPUT,
                isBusy: false
            };
            asiAppendMessage(asiCreateMessage(
                'assistant',
                'Qual é a descrição da Função Composta?'
            ));
            asiUpdateComposerState();
            input.focus();
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_COMPOSTA_DESCRIPTION_INPUT) {
            const description = rawMessage.trim();
            if (!description) {
                asiAppendMessage(asiCreateMessage('assistant', 'Informe uma descrição válida para a Função Composta.'));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_COMPOSTA_DESCRIPTION_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            if (description.length > 80) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    `A descrição não pode ultrapassar o tamanho máximo de 80 caracteres (tem ${description.length} caracteres).\nPor favor, corrija e envie novamente.`
                ));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_COMPOSTA_DESCRIPTION_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgCreateDescription: description,
                awaitingInput: ASI_PFCG_COMPOSTA_CHILDREN_INPUT,
                isBusy: false
            };
            asiAppendMessage(asiCreateMessage(
                'assistant',
                'Envie as funções componentes (roles filhas) separadas por vírgula ou espaço (Ex.: Z_ROLE_01, Z_ROLE_02).'
            ));
            asiUpdateComposerState();
            input.focus();
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_COMPOSTA_CHILDREN_INPUT) {
            const childRoles = asiNormalizePfcgTcodes(rawMessage);
            if (childRoles.length === 0) {
                asiAppendMessage(asiCreateMessage('assistant', 'Informe pelo menos uma função componente (role filha) válida. Separe por vírgula (ex.: Z_FI_01, Z_FI_02).'));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_COMPOSTA_CHILDREN_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgCreateChildRoles: childRoles,
                awaitingInput: '',
                isBusy: false
            };
            asiUpdateComposerState();
            asiAskPfcgTransportMode();
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_INDIVIDUAL_ROLE_NAME_INPUT) {
            return ASI_PFCG_INDIVIDUAL_ROLE_NAME_PLACEHOLDER;
        }
        if (asiConversationState.awaitingInput === ASI_PFCG_INDIVIDUAL_DESCRIPTION_INPUT) {
            return ASI_PFCG_INDIVIDUAL_DESCRIPTION_PLACEHOLDER;
        }
        if (asiConversationState.awaitingInput === ASI_PFCG_INDIVIDUAL_TCODES_INPUT) {
            return ASI_PFCG_INDIVIDUAL_TCODES_PLACEHOLDER;
        }
        if (asiConversationState.awaitingInput === ASI_PFCG_TRANSPORT_CREATE_DESCRIPTION_INPUT) {
            return `Ex.: Criação de função PFCG em ${asiPfcgSystem}`;
        }
        if (asiConversationState.awaitingInput === ASI_PFCG_DELETE_ROLE_NAME_INPUT) {
            return ASI_PFCG_DELETE_ROLE_NAME_PLACEHOLDER;
        }
        if (asiConversationState.awaitingInput === ASI_PFCG_DELETE_TRANSPORT_CREATE_DESCRIPTION_INPUT) {
            return `Ex.: Eliminação de função PFCG em ${asiPfcgSystem}`;
        }
        if (asiConversationState.awaitingInput === ASI_OBYC_ANALYSIS_TABLE_INPUT) {
            return ASI_OBYC_ANALYSIS_TABLE_PLACEHOLDER;
        }
        if (asiConversationState.awaitingInput === ASI_OBYC_ANALYSIS_FILTERS_INPUT) {
            return ASI_OBYC_ANALYSIS_FILTERS_PLACEHOLDER;
        }
        if (asiConversationState.awaitingInput === ASI_USER_SEARCH_INPUT_NAME) {
            return 'Ex.: Clayton Silva ou Silva';
        }
        if (asiConversationState.awaitingInput === ASI_USER_SEARCH_INPUT_EMAIL) {
            return 'Ex.: clayton.silva@salsajeans.com';
        }
        if (asiConversationState.awaitingInput === ASI_USER_SEARCH_INPUT_DIRECT || asiConversationState.awaitingInput === ASI_USER_PASSWORD_CHANGE_USER_INPUT) {
            return 'Ex.: CLOPES ou S80001977';
        }
        return ASI_DEFAULT_PLACEHOLDER;
    }

    function asiNormalizePfcgTcodes(raw) {
        const text = String(raw || '').replace(/\r/g, '\n').replace(/\t/g, ' ');
        const parts = text.split(/[;,\n ]+/);
        const out = [];
        const seen = new Set();
        for (const part of parts) {
            let value = String(part || '').trim().toUpperCase();
            if (!value) continue;
            if (value.startsWith('/N') || value.startsWith('/O')) {
                value = value.slice(2).trim();
            }
            if (!value || seen.has(value)) continue;
            seen.add(value);
            out.push(value);
        }
        return out;
    }

    function asiNormalizePfcgRoleName(value) {
        return String(value || '').trim().toUpperCase();
    }

    function asiIsValidPfcgRoleName(roleName) {
        return Boolean(roleName) && ASI_PFCG_ROLE_PATTERN.test(roleName);
    }

    function asiBuildStepChecklistHtml(steps) {
        const list = Array.isArray(steps) && steps.length > 0 ? steps : [
            { label: 'Enviar pedido ao worker SAP', status: 'active' },
            { label: 'Consultar e validar dados no SAP', status: 'pending' },
            { label: 'Preparar resultado', status: 'pending' },
        ];
        const itemsHtml = list.map((step) => {
            const st = step.status || 'pending';
            let iconHtml = '';
            if (st === 'done') {
                iconHtml = `<span class="asi-step-icon" aria-hidden="true">
                    <svg width="17" height="17" viewBox="0 0 20 20" fill="none">
                        <circle cx="10" cy="10" r="8" stroke="#16a34a" stroke-width="1.7" fill="#f0fdf4"></circle>
                        <path d="M6.5 10.3l2.2 2.2 4.8-5" stroke="#16a34a" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"></path>
                    </svg>
                </span>`;
            } else if (st === 'active') {
                iconHtml = `<span class="asi-step-icon asi-step-icon--spin" aria-hidden="true">
                    <svg width="17" height="17" viewBox="0 0 20 20" fill="none">
                        <circle cx="10" cy="10" r="7.5" stroke="#cbd5e1" stroke-width="1.8"></circle>
                        <path d="M10 2.5A7.5 7.5 0 0 1 17.5 10" stroke="#475569" stroke-width="2" stroke-linecap="round"></path>
                    </svg>
                </span>`;
            } else {
                iconHtml = `<span class="asi-step-icon" aria-hidden="true">
                    <svg width="17" height="17" viewBox="0 0 20 20" fill="none">
                        <circle cx="10" cy="10" r="7.5" stroke="#94a3b8" stroke-width="1.5" stroke-dasharray="3.2 2.6"></circle>
                    </svg>
                </span>`;
            }
            const itemClass = st === 'done'
                ? 'asi-step-item asi-step-item--done'
                : (st === 'active' ? 'asi-step-item asi-step-item--active' : 'asi-step-item asi-step-item--pending');
            return `<div class="${itemClass}">${iconHtml}<span>${escapeHtml(step.label || '')}</span></div>`;
        }).join('');
        return `<div class="asi-steps-card" role="status" aria-live="polite" aria-label="A processar pedido">${itemsHtml}</div>`;
    }

    function asiGetStepsForAction(actionName, label = '', activeIndex = 0) {
        const key = String(actionName || '').toLowerCase();
        let labels;
        if (key === 'su53') {
            labels = [
                'Validar ligação RFC ao SAP',
                'Consultar erros de autorização SU53',
                'Cruzar com a matriz de perfis',
                'Preparar diagnóstico e ações sugeridas',
            ];
        } else if (key === 'atribuir_su53') {
            labels = [
                'Validar pré-requisitos e ligação SAP',
                'Atribuir funções e objetos em falta',
                'Confirmar alterações e gerar relatório',
            ];
        } else if (key) {
            labels = [
                'Validar ligação ao worker e ambiente SAP',
                `Executar ${label || actionName} no SAP`,
                'Consolidar resultados e pendências',
            ];
        } else {
            labels = [
                'Enviar pedido ao worker SAP',
                'Consultar e validar dados no SAP',
                'Preparar resposta',
            ];
        }
        return labels.map((text, idx) => ({
            label: text,
            status: idx < activeIndex ? 'done' : (idx === activeIndex ? 'active' : 'pending'),
        }));
    }

    function asiBuildPfcgProcessingHtml(roleName) {
        return asiBuildStepChecklistHtml([
            { label: `Ligar ao SAP ${asiPfcgSystem} via RFC`, status: 'done' },
            { label: `Analisar função ${roleName}`, status: 'active' },
            { label: 'Estruturar resultado', status: 'pending' },
        ]);
    }

    function asiBuildPfcgDetailRow(label, value) {
        if (value === null || value === undefined || value === '') return '';
        return `
            <div class="asi-pfcg-summary-item">
                <div style="font-size:0.72rem;font-weight:700;letter-spacing:0.04em;text-transform:uppercase;color:var(--text-secondary);">${escapeHtml(label)}</div>
                <div style="font-size:0.84rem;font-weight:600;color:var(--text-primary);word-break:break-word;">${escapeHtml(String(value))}</div>
            </div>
        `;
    }

    function asiBuildPfcgExcelSummaryItem(label, value) {
        if (value === null || value === undefined || value === '') return '';
        return `
            <div class="asi-pfcg-excel-summary-item">
                <div class="asi-pfcg-excel-summary-label">${escapeHtml(String(label).toUpperCase())}</div>
                <div class="asi-pfcg-excel-summary-value">${escapeHtml(String(value))}</div>
            </div>
        `;
    }

    function asiEnsurePfcgResultStyles() {
        if (document.getElementById('asi-pfcg-result-styles')) return;
        const style = document.createElement('style');
        style.id = 'asi-pfcg-result-styles';
        style.textContent = `
            .asi-pfcg-result-card {
                white-space: normal;
                width: 100%;
            }

            .asi-pfcg-result-shell {
                margin-top: 8px;
                padding-top: 8px;
                border-top: 1px solid rgba(148, 163, 184, 0.18);
            }

            .asi-pfcg-summary-grid {
                display: grid;
                grid-template-columns: repeat(2, minmax(0, 1fr));
                gap: 12px 18px;
                margin-top: 14px;
                padding-top: 10px;
                border-top: 1px solid rgba(148, 163, 184, 0.2);
            }

            .asi-pfcg-summary-item {
                display: grid;
                grid-template-columns: 92px minmax(0, 1fr);
                gap: 12px;
                align-items: start;
                min-width: 0;
            }

            .asi-pfcg-excel-summary-grid {
                display: grid;
                grid-template-columns: repeat(4, minmax(0, 1fr));
                gap: 16px;
                width: 100%;
                align-items: start;
            }

            .asi-pfcg-excel-summary-item {
                display: flex;
                flex-direction: column;
                gap: 4px;
                min-width: 0;
            }

            .asi-pfcg-excel-summary-label {
                font-size: 11px;
                line-height: 1.2;
                letter-spacing: 0.08em;
                text-transform: uppercase;
                color: var(--text-secondary);
                font-weight: 700;
            }

            .asi-pfcg-excel-summary-value {
                min-width: 0;
                overflow-wrap: anywhere;
                word-break: break-word;
                line-height: 1.35;
                color: var(--text-primary);
                font-size: 13px;
                font-weight: 600;
            }

            .asi-pfcg-excel-summary-note {
                margin-top: 10px;
                font-size: 0.82rem;
                color: var(--text-secondary);
                line-height: 1.35;
                overflow-wrap: anywhere;
            }

            .asi-pfcg-result-heading-row {
                display: flex;
                align-items: center;
                justify-content: space-between;
                gap: 12px;
                flex-wrap: wrap;
            }

            .asi-pfcg-result-grid {
                display: grid;
                grid-template-columns: repeat(4, minmax(0, 1fr));
                column-gap: 20px;
                row-gap: 14px;
                margin-top: 8px;
                align-items: start;
                width: 100%;
            }

            .asi-pfcg-result-field {
                min-width: 0;
                overflow-wrap: anywhere;
            }

            .asi-pfcg-result-field--span2 {
                grid-column: span 2;
            }

            .asi-pfcg-result-value--nowrap {
                white-space: nowrap;
                overflow: hidden;
                text-overflow: ellipsis;
            }

            .asi-pfcg-result-label {
                display: block;
                margin: 0 0 2px;
                font-size: 0.7rem;
                font-weight: 700;
                letter-spacing: 0.05em;
                text-transform: uppercase;
                color: var(--text-secondary);
                line-height: 1.15;
            }

            .asi-pfcg-result-value {
                display: block;
                margin: 0;
                font-size: 0.84rem;
                font-weight: 600;
                color: var(--text-primary);
                line-height: 1.25;
                word-break: break-word;
                overflow-wrap: anywhere;
            }

            .asi-pfcg-result-pill {
                display: inline-flex;
                align-items: center;
                gap: 6px;
                padding: 2px 7px;
                line-height: 1;
                border-radius: 999px;
                font-size: 0.68rem;
                font-weight: 800;
                letter-spacing: 0.03em;
                text-transform: uppercase;
                background: rgba(148, 163, 184, 0.12);
                color: var(--text-secondary);
                white-space: nowrap;
            }

            .asi-pfcg-result-pill--success {
                background: rgba(22, 163, 74, 0.12);
                color: #16a34a;
            }

            .asi-pfcg-result-pill--warning {
                background: rgba(245, 158, 11, 0.12);
                color: #f59e0b;
            }

            .asi-pfcg-result-heading {
                display: flex;
                align-items: center;
                gap: 8px;
                font-size: 0.86rem;
                font-weight: 700;
                line-height: 1.2;
            }

            .asi-pfcg-result-note {
                margin-top: 8px;
                font-size: 0.78rem;
                line-height: 1.3;
                color: var(--text-secondary);
            }

            .asi-obyc-header {
                display: flex;
                align-items: flex-start;
                justify-content: space-between;
                gap: 12px;
                flex-wrap: wrap;
            }

            .asi-obyc-subtitle {
                margin-top: 2px;
                font-size: 0.78rem;
                font-weight: 600;
                color: var(--text-secondary);
                overflow-wrap: anywhere;
            }

            .asi-obyc-header-meta {
                font-size: 0.72rem;
                font-weight: 700;
                letter-spacing: 0.04em;
                text-transform: uppercase;
                color: var(--text-secondary);
                white-space: nowrap;
            }

            .asi-obyc-summary-block {
                margin-top: 14px;
                padding-top: 10px;
                border-top: 1px solid rgba(148, 163, 184, 0.2);
            }

            .asi-obyc-summary-title {
                margin-bottom: 10px;
                font-size: 0.7rem;
                font-weight: 700;
                letter-spacing: 0.06em;
                text-transform: uppercase;
                color: var(--text-secondary);
            }

            .asi-obyc-summary-grid {
                display: grid;
                grid-template-columns: repeat(4, minmax(0, 1fr));
                column-gap: 16px;
                row-gap: 12px;
            }

            .asi-obyc-summary-item {
                display: flex;
                flex-direction: column;
                gap: 4px;
                min-width: 0;
            }

            .asi-obyc-summary-label {
                font-size: 11px;
                line-height: 1.2;
                letter-spacing: 0.06em;
                text-transform: uppercase;
                color: var(--text-secondary);
                font-weight: 700;
            }

            .asi-obyc-summary-value {
                min-width: 0;
                overflow-wrap: anywhere;
                word-break: break-word;
                font-size: 13px;
                font-weight: 700;
                color: var(--text-primary);
            }

            .asi-obyc-summary-note {
                margin-top: 10px;
                font-size: 0.82rem;
                line-height: 1.35;
                color: var(--text-secondary);
                overflow-wrap: anywhere;
            }

            .asi-obyc-result-table-wrap {
                margin-top: 14px;
                border: 1px solid rgba(148, 163, 184, 0.18);
                border-radius: 8px;
                overflow-x: auto;
            }

            .asi-obyc-result-table {
                display: flex;
                flex-direction: column;
                min-width: 480px;
            }

            .asi-obyc-result-table-head,
            .asi-obyc-result-table-row {
                display: grid;
                grid-template-columns: 56px 130px minmax(0, 1fr) minmax(0, 1fr);
                gap: 10px;
                padding: 8px 10px;
                align-items: start;
            }

            .asi-obyc-result-table-head {
                font-size: 0.68rem;
                font-weight: 700;
                letter-spacing: 0.04em;
                text-transform: uppercase;
                color: var(--text-secondary);
                background: var(--bg-secondary, #f8fafc);
                border-bottom: 1px solid rgba(148, 163, 184, 0.18);
            }

            .asi-obyc-result-table-row {
                font-size: 0.78rem;
                color: var(--text-primary);
                border-bottom: 1px solid rgba(148, 163, 184, 0.12);
            }

            .asi-obyc-result-table-row:last-child {
                border-bottom: none;
            }

            .asi-obyc-result-table-cell {
                min-width: 0;
                overflow-wrap: anywhere;
            }

            .asi-obyc-result-table-cell--row {
                font-weight: 700;
                color: var(--text-secondary);
            }

            .asi-obyc-status-pill {
                display: inline-flex;
                align-items: center;
                padding: 2px 8px;
                line-height: 1;
                border-radius: 999px;
                font-size: 0.68rem;
                font-weight: 800;
                letter-spacing: 0.03em;
                text-transform: uppercase;
                white-space: nowrap;
                background: rgba(148, 163, 184, 0.12);
                color: var(--text-secondary);
            }

            .asi-obyc-status-pill--warning,
            .asi-obyc-result-table-row.asi-obyc-status-pill--warning {
                background: rgba(245, 158, 11, 0.12);
                color: #b45309;
            }

            .asi-obyc-status-pill--danger,
            .asi-obyc-result-table-row.asi-obyc-status-pill--danger {
                background: rgba(220, 38, 38, 0.1);
                color: #dc2626;
            }

            .asi-obyc-status-pill--neutral {
                background: rgba(148, 163, 184, 0.12);
                color: var(--text-secondary);
            }

            @media (max-width: 900px) {
                .asi-pfcg-excel-summary-grid {
                    grid-template-columns: repeat(2, minmax(0, 1fr));
                }
                .asi-pfcg-result-grid {
                    grid-template-columns: repeat(2, minmax(0, 1fr));
                }
                .asi-pfcg-summary-grid {
                    grid-template-columns: 1fr;
                }
                .asi-obyc-summary-grid {
                    grid-template-columns: repeat(2, minmax(0, 1fr));
                }
            }

            @media (max-width: 550px) {
                .asi-pfcg-excel-summary-grid {
                    grid-template-columns: 1fr;
                }
                .asi-pfcg-result-grid {
                    grid-template-columns: 1fr;
                }
                .asi-pfcg-result-field--span2 {
                    grid-column: span 1;
                }
                .asi-pfcg-summary-grid {
                    grid-template-columns: 1fr;
                }
                .asi-obyc-summary-grid {
                    grid-template-columns: 1fr;
                }
                .asi-obyc-header {
                    flex-direction: column;
                }
            }
        `;
        document.head.appendChild(style);
    }

    function asiBuildPfcgResultField(label, value, extraValueClass, isSpan2 = false) {
        if (value === null || value === undefined || value === '') return '';
        const valueClass = extraValueClass ? `asi-pfcg-result-value ${extraValueClass}` : 'asi-pfcg-result-value';
        const spanClass = isSpan2 ? ' asi-pfcg-result-field--span2' : '';
        return `
            <div class="asi-pfcg-result-field${spanClass}">
                <span class="asi-pfcg-result-label">${escapeHtml(label)}</span>
                <span class="${valueClass}">${escapeHtml(String(value))}</span>
            </div>
        `;
    }

    function asiBuildPfcgSuccessHtml(result) {
        asiEnsurePfcgResultStyles();
        const isExisting = result.status === 'EXISTE';
        const heading = isExisting
            ? '✓ Função encontrada em PRD'
            : '○ Função não encontrada em PRD';
        const accent = isExisting ? '#16a34a' : '#f59e0b';
        const roleInExcel = result.role_in_excel || result.role || '';
        const topRightStatus = `<span class="asi-pfcg-result-pill ${isExisting ? 'asi-pfcg-result-pill--success' : 'asi-pfcg-result-pill--warning'}">${escapeHtml(result.status || '')}</span>`;
        const note = result.status === 'NAO_EXISTE'
            ? `<div class="asi-pfcg-result-note">Podemos continuar com a preparação para criação do Perfil de Autorização.</div>`
            : '';

        const rowFields = isExisting
            ? [
                asiBuildPfcgResultField('Função', result.role || roleInExcel, 'asi-pfcg-result-value--nowrap'),
                asiBuildPfcgResultField('Descrição', result.description, '', true),
                asiBuildPfcgResultField('Idioma', result.language),
                asiBuildPfcgResultField('Sistema', result.system),
                asiBuildPfcgResultField('Cliente', result.client)
            ].join('')
            : [
                asiBuildPfcgResultField('Função', result.role || roleInExcel, 'asi-pfcg-result-value--nowrap'),
                asiBuildPfcgResultField('Sistema', result.system),
                asiBuildPfcgResultField('Cliente', result.client)
            ].join('');

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${accent};">${heading}</div>
                    ${topRightStatus}
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${rowFields}
                    </div>
                    ${note}
                </div>
            </div>
        `;
    }

    function asiBuildPfcgErrorHtml(message, detail = '') {
        const safeDetail = detail ? `<div style="margin-top:10px;font-size:0.78rem;color:var(--text-secondary);">${escapeHtml(detail)}</div>` : '';
        return `
            <div>
                <div style="font-weight:700;color:#dc2626;">${escapeHtml(message)}</div>
                ${safeDetail}
            </div>
        `;
    }

    // Consulta o estado do worker Windows (GET /api/worker/status). Qualquer
    // falha de rede/parsing é tratada como "offline" (mais seguro do que
    // arrancar um job que nunca vai ser reclamado).
    async function asiCheckWorkerOnline() {
        try {
            const response = await fetch('/api/worker/status', { headers: { 'Accept': 'application/json' } });
            if (!response.ok) return false;
            const data = await response.json().catch(() => ({}));
            return Boolean(data && data.status === 'online');
        } catch (error) {
            return false;
        }
    }

    // Guarda de pré-voo a chamar como primeira instrução de qualquer fluxo que
    // crie um job para o worker Windows: evita iniciar um job que ficaria
    // preso em "pending" (ou, no caso de rotas que aguardam a conclusão no
    // backend, como o F110, um timeout de vários minutos) quando o worker
    // está desligado. Mostra um aviso imediato e devolve false nesse caso.
    async function asiEnsureWorkerOnlineOrWarn() {
        const online = await asiCheckWorkerOnline();
        if (online) return true;

        asiAppendMessage(asiCreateMessage(
            'assistant',
            'O worker Windows está desligado.',
            {
                html: asiBuildPfcgErrorHtml(
                    'O worker Windows está desligado.',
                    'Ligue o worker no computador Windows e tente novamente.'
                )
            }
        ));
        asiConversationState = { ...asiConversationState, isBusy: false };
        asiUpdateComposerState();
        return false;
    }

    function asiBuildPfcgGenericProcessingHtml(message) {
        return asiBuildStepChecklistHtml([
            { label: String(message || 'A processar pedido no SAP...'), status: 'active' },
            { label: 'Validar resposta do worker', status: 'pending' },
            { label: 'Apresentar resultado', status: 'pending' },
        ]);
    }

    function asiBuildThinkingIndicatorHtml() {
        return asiBuildStepChecklistHtml([
            { label: 'Enviar pedido ao worker SAP', status: 'active' },
            { label: 'Consultar dados no SAP', status: 'pending' },
            { label: 'Preparar resultado', status: 'pending' },
        ]);
    }

    function asiPfcgTransportModeLabel(mode) {
        const normalized = String(mode || 'LOCAL').toUpperCase();
        if (normalized === 'CREATE_REQUEST') return 'Nova Request';
        if (normalized === 'EXISTING_REQUEST') return 'Request existente';
        return 'Local (sem transporte)';
    }

    function asiBuildPfcgIndividualPreviewHtml(result) {
        asiEnsurePfcgResultStyles();
        const tcodes = Array.isArray(result.tcodes) ? result.tcodes : [];
        const transport = result.transport || {};
        const transportLabel = asiPfcgTransportModeLabel(transport.transport_mode);
        const transportValue = transport.request_number
            ? `${transportLabel} — ${transport.request_number}`
            : transportLabel;
        const isComposta = result.tipo === 'Função Composta' || Array.isArray(result.child_roles);
        const childRoles = Array.isArray(result.child_roles) ? result.child_roles : [];
        const rowFields = isComposta
            ? [
                asiBuildPfcgResultField('Ambiente', result.environment || 'DEV'),
                asiBuildPfcgResultField('Função Composta', result.role, 'asi-pfcg-result-value--nowrap'),
                asiBuildPfcgResultField('Descrição', result.description),
                asiBuildPfcgResultField('Total Componentes', childRoles.length),
                asiBuildPfcgResultField('Funções Componentes', childRoles.join(', '), '', true),
                asiBuildPfcgResultField('Transporte', transportValue, '', true)
            ].join('')
            : [
                asiBuildPfcgResultField('Ambiente', result.environment || 'DEV'),
                asiBuildPfcgResultField('Função', result.role, 'asi-pfcg-result-value--nowrap'),
                asiBuildPfcgResultField('Descrição', result.description),
                asiBuildPfcgResultField('Total', result.tcodes_count != null ? result.tcodes_count : tcodes.length),
                asiBuildPfcgResultField('Transações', tcodes.join(', '), '', true),
                asiBuildPfcgResultField('Transporte', transportValue, '', true)
            ].join('');

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#f59e0b;">⚠ Confirme antes de criar em ${asiPfcgSystem}</div>
                    <span class="asi-pfcg-result-pill asi-pfcg-result-pill--warning">PREVIEW</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${rowFields}
                    </div>
                    <div class="asi-pfcg-result-note">Esta ação cria uma função PFCG real em ${asiPfcgSystem} via RFC (sem SAP GUI). Reveja os dados antes de confirmar.</div>
                </div>
            </div>
        `;
    }

    function asiBuildPfcgDeletePreviewHtml(result) {
        asiEnsurePfcgResultStyles();
        const tcodes = Array.isArray(result.tcodes) ? result.tcodes : [];
        const transport = result.transport || {};
        const transportLabel = asiPfcgTransportModeLabel(transport.transport_mode);
        const transportValue = transport.request_number
            ? `${transportLabel} — ${transport.request_number}`
            : transportLabel;
        const usersCount = Number(result.users_count || 0);
        const usersValue = usersCount > 0
            ? `<span style="color:#dc2626;font-weight:700;">⚠ ${usersCount} utilizador(es) atribuído(s)</span>`
            : '0 utilizadores';

        const rowFields = [
            asiBuildPfcgResultField('Ambiente', result.environment || 'DEV'),
            asiBuildPfcgResultField('Função', result.role, 'asi-pfcg-result-value--nowrap'),
            asiBuildPfcgResultField('Descrição', result.description),
            asiBuildPfcgResultField('Utilizadores', usersValue),
            asiBuildPfcgResultField('Transações', tcodes.length ? tcodes.join(', ') : '(Nenhuma)', '', true),
            asiBuildPfcgResultField('Transporte', transportValue, '', true)
        ].join('');

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#dc2626;">⚠ Confirme a eliminação em ${asiPfcgSystem}</div>
                    <span class="asi-pfcg-result-pill asi-pfcg-result-pill--warning" style="background:rgba(220,38,38,0.12);color:#dc2626;">DELETE PREVIEW</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${rowFields}
                    </div>
                    <div class="asi-pfcg-result-note" style="color:#dc2626;font-weight:600;">Esta ação ELIMINA permanentemente a função PFCG em ${asiPfcgSystem} via RFC. Reveja com atenção antes de confirmar.</div>
                </div>
            </div>
        `;
    }

    function asiBuildPfcgDeleteResultHtml(result) {
        asiEnsurePfcgResultStyles();
        const ok = result.ok === true;
        const status = String(result.status || (ok ? 'DELETED' : 'ERROR'));
        const accent = ok ? '#16a34a' : '#dc2626';
        const heading = ok ? `✓ Função eliminada em ${asiPfcgSystem}` : `✗ Falha na eliminação em ${asiPfcgSystem}`;
        const pillClass = ok ? 'asi-pfcg-result-pill--success' : 'asi-pfcg-result-pill--warning';

        const resultTransportLabel = asiPfcgTransportModeLabel(result.transport_mode);
        const resultTransportValue = result.transport_request
            ? `${resultTransportLabel} — ${result.transport_request}`
            : resultTransportLabel;

        const rowFields = ok
            ? [
                asiBuildPfcgResultField('Ambiente', result.environment || 'DEV'),
                asiBuildPfcgResultField('Função', result.role, 'asi-pfcg-result-value--nowrap'),
                asiBuildPfcgResultField('Transporte', resultTransportValue, '', true)
            ].join('')
            : [
                asiBuildPfcgResultField('Ambiente', result.environment || 'DEV'),
                asiBuildPfcgResultField('Função', result.role, 'asi-pfcg-result-value--nowrap'),
                asiBuildPfcgResultField('Tipo de erro', result.error_type, '', true)
            ].join('');

        const message = !ok && result.message
            ? `<div class="asi-pfcg-result-note">${escapeHtml(String(result.message))}</div>`
            : '';

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${accent};">${heading}</div>
                    <span class="asi-pfcg-result-pill ${pillClass}">${escapeHtml(status)}</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${rowFields}
                    </div>
                    ${message}
                </div>
            </div>
        `;
    }

    function asiBuildPfcgBulkDeleteStatusPill(item) {
        if (item.ok) return `<span class="asi-pfcg-status-pill asi-pfcg-status-pill--ativo">OK</span>`;
        if (item.status === 'NOT_FOUND') return `<span class="asi-pfcg-status-pill asi-pfcg-status-pill--futuro">NÃO EXISTE</span>`;
        return `<span class="asi-pfcg-status-pill asi-pfcg-status-pill--expirado">ERRO</span>`;
    }

    function asiBuildPfcgBulkDeletePreviewHtml(result) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const items = Array.isArray(result.items) ? result.items : [];
        const transport = result.transport || {};
        const transportLabel = asiPfcgTransportModeLabel(transport.transport_mode);
        const transportValue = transport.request_number
            ? `${transportLabel} — ${transport.request_number}`
            : transportLabel;

        const body = items.length
            ? items.map((item) => `
                <tr>
                    <td style="font-family:monospace;">${escapeHtml(item.role || '')}</td>
                    <td>${item.ok ? escapeHtml(item.description || '-') : escapeHtml(item.message || '-')}</td>
                    <td>${asiBuildPfcgBulkDeleteStatusPill(item)}</td>
                </tr>
            `).join('')
            : `<tr><td colspan="3" class="asi-pfcg-list-empty">Sem funções.</td></tr>`;

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#dc2626;">⚠ Confirme a eliminação em massa em ${asiPfcgSystem}</div>
                    <span class="asi-pfcg-result-pill asi-pfcg-result-pill--warning" style="background:rgba(220,38,38,0.12);color:#dc2626;">DELETE PREVIEW</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${asiBuildPfcgResultField('Ambiente', result.environment || 'DEV')}
                        ${asiBuildPfcgResultField('Funções encontradas', `${result.found_count || 0}/${items.length}`)}
                        ${asiBuildPfcgResultField('Transporte', transportValue, '', true)}
                    </div>
                    <div class="asi-pfcg-list-wrap">
                        <div class="asi-pfcg-list-scroll">
                            <table class="asi-pfcg-list-table">
                                <thead><tr><th>Função</th><th>Descrição / Mensagem</th><th>Estado</th></tr></thead>
                                <tbody>${body}</tbody>
                            </table>
                        </div>
                    </div>
                    <div class="asi-pfcg-result-note" style="color:#dc2626;font-weight:600;">Esta ação ELIMINA permanentemente, em ${asiPfcgSystem}, todas as funções acima marcadas como "OK". Reveja com atenção antes de confirmar.</div>
                </div>
            </div>
        `;
    }

    function asiBuildPfcgBulkDeleteResultHtml(result) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const ok = result.ok === true;
        const items = Array.isArray(result.items) ? result.items : [];
        const deletedCount = Number(result.deleted_count || 0);
        const totalCount = items.length;
        const heading = ok
            ? `✓ ${deletedCount}/${totalCount} função(ões) eliminada(s) em ${asiPfcgSystem}`
            : `✗ Falha na eliminação em massa em ${asiPfcgSystem}`;
        const pillClass = ok ? 'asi-pfcg-result-pill--success' : 'asi-pfcg-result-pill--warning';
        const status = String(result.status || (ok ? 'DELETED' : 'ERROR'));

        const resultTransportLabel = asiPfcgTransportModeLabel(result.transport_mode);
        const resultTransportValue = result.transport_request
            ? `${resultTransportLabel} — ${result.transport_request}`
            : resultTransportLabel;

        const body = items.length
            ? items.map((item) => `
                <tr>
                    <td style="font-family:monospace;">${escapeHtml(item.role || '')}</td>
                    <td>${item.ok ? 'Eliminada com sucesso.' : escapeHtml(item.message || '-')}</td>
                    <td>${asiBuildPfcgBulkDeleteStatusPill(item)}</td>
                </tr>
            `).join('')
            : `<tr><td colspan="3" class="asi-pfcg-list-empty">Sem funções.</td></tr>`;

        const topMessage = result.message
            ? `<div class="asi-pfcg-result-note">${escapeHtml(String(result.message))}</div>`
            : '';

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${ok ? '#16a34a' : '#dc2626'};">${heading}</div>
                    <span class="asi-pfcg-result-pill ${pillClass}">${escapeHtml(status)}</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${asiBuildPfcgResultField('Ambiente', result.environment || 'DEV')}
                        ${asiBuildPfcgResultField('Transporte', resultTransportValue, '', true)}
                    </div>
                    <div class="asi-pfcg-list-wrap">
                        <div class="asi-pfcg-list-scroll">
                            <table class="asi-pfcg-list-table">
                                <thead><tr><th>Função</th><th>Resultado</th><th>Estado</th></tr></thead>
                                <tbody>${body}</tbody>
                            </table>
                        </div>
                    </div>
                    ${topMessage}
                </div>
            </div>
        `;
    }

    function asiBuildPfcgIndividualResultHtml(result) {
        asiEnsurePfcgResultStyles();
        const ok = result.ok === true;
        const status = String(result.status || (ok ? 'CREATED' : 'ERROR'));
        const isPartial = status === 'PARTIAL_FAILURE';
        const accent = ok ? '#16a34a' : (isPartial ? '#f59e0b' : '#dc2626');
        const heading = ok ? `✓ Função criada em ${asiPfcgSystem}` : (isPartial ? `⚠ Criação parcial em ${asiPfcgSystem}` : `✗ Falha na criação em ${asiPfcgSystem}`);
        const pillClass = ok ? 'asi-pfcg-result-pill--success' : 'asi-pfcg-result-pill--warning';

        const resultTransportLabel = asiPfcgTransportModeLabel(result.transport_mode);
        const resultTransportValue = result.transport_request
            ? `${resultTransportLabel} — ${result.transport_request}`
            : resultTransportLabel;
        const isCompostaResult = result.tipo === 'Função Composta' || Array.isArray(result.child_roles);
        const childRolesRes = Array.isArray(result.child_roles) ? result.child_roles : [];

        // Passo adicional (SAP GUI Scripting via PFCG_MASS_TRANSPORT) executado pelo worker depois
        // da criação por RFC — PRGN_RFC_CREATE_ACTIVITY_GROUP não vincula a função à Request sozinho.
        // Mostrado sempre que existe uma Request (result.transport_request), para nunca sugerir um
        // vínculo que não foi confirmado.
        const transportAssignment = result.transport_assignment || null;
        const transportAssignmentValue = transportAssignment
            ? (transportAssignment.ok === true ? '✓ Confirmado' : '⚠ Requer ação manual (ver nota abaixo)')
            : '';
        const transportAssignmentField = result.transport_request
            ? asiBuildPfcgResultField('Vínculo ao transporte', transportAssignmentValue, '', true)
            : '';

        const rowFields = ok
            ? (isCompostaResult
                ? [
                    asiBuildPfcgResultField('Ambiente', result.environment || 'DEV'),
                    asiBuildPfcgResultField('Função Composta', result.role, 'asi-pfcg-result-value--nowrap'),
                    asiBuildPfcgResultField('Descrição', result.description),
                    asiBuildPfcgResultField('Total Componentes', childRolesRes.length),
                    asiBuildPfcgResultField('Funções Componentes', childRolesRes.join(', '), '', true),
                    asiBuildPfcgResultField('Transporte', resultTransportValue, '', true),
                    transportAssignmentField
                ].join('')
                : [
                    asiBuildPfcgResultField('Ambiente', result.environment || 'DEV'),
                    asiBuildPfcgResultField('Função', result.role, 'asi-pfcg-result-value--nowrap'),
                    asiBuildPfcgResultField('Descrição', result.description),
                    asiBuildPfcgResultField('Perfil gerado', result.profile_generated === true ? 'Sim' : (result.profile_generated === false ? 'Não' : '')),
                    asiBuildPfcgResultField('Transações pedidas', result.tcodes_requested),
                    asiBuildPfcgResultField('Transações criadas', result.tcodes_created),
                    asiBuildPfcgResultField('Transporte', resultTransportValue, '', true),
                    transportAssignmentField
                ].join(''))
            : [
                asiBuildPfcgResultField('Ambiente', result.environment || 'DEV'),
                asiBuildPfcgResultField('Função', result.role, 'asi-pfcg-result-value--nowrap'),
                asiBuildPfcgResultField('Tipo de erro', result.error_type, '', true)
            ].join('');

        const message = !ok && result.message
            ? `<div class="asi-pfcg-result-note">${escapeHtml(String(result.message))}</div>`
            : '';
        const transportAssignmentNote = transportAssignment && transportAssignment.ok !== true
            ? `<div class="asi-pfcg-result-note" style="color:#f59e0b;font-weight:600;">⚠ ${escapeHtml(String(transportAssignment.message || 'Não foi possível confirmar a atribuição da função ao transporte. Verifique manualmente.'))}</div>`
            : '';

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${accent};">${heading}</div>
                    <span class="asi-pfcg-result-pill ${pillClass}">${escapeHtml(status)}</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${rowFields}
                    </div>
                    ${message}
                    ${transportAssignmentNote}
                </div>
            </div>
        `;
    }

    function asiEnsurePfcgListStyles() {
        if (document.getElementById('asi-pfcg-list-styles')) return;
        const style = document.createElement('style');
        style.id = 'asi-pfcg-list-styles';
        style.textContent = `
            .asi-pfcg-list-wrap {
                margin-top: 6px;
            }

            .asi-pfcg-list-scroll {
                max-height: 300px;
                overflow-y: auto;
                border: 1px solid rgba(148, 163, 184, 0.18);
                border-radius: 8px;
            }

            .asi-pfcg-list-table {
                width: 100%;
                border-collapse: collapse;
            }

            .asi-pfcg-list-table th,
            .asi-pfcg-list-table td {
                padding: 6px 10px;
                font-size: 0.78rem;
                text-align: left;
                border-bottom: 1px solid rgba(148, 163, 184, 0.12);
                overflow-wrap: anywhere;
            }

            .asi-pfcg-list-table th {
                position: sticky;
                top: 0;
                font-size: 0.68rem;
                font-weight: 700;
                letter-spacing: 0.04em;
                text-transform: uppercase;
                color: var(--text-secondary);
                background: var(--bg-secondary, #f8fafc);
            }

            .asi-pfcg-list-table td {
                color: var(--text-primary);
                font-weight: 600;
            }

            .asi-pfcg-list-table tbody tr:last-child td {
                border-bottom: none;
            }

            .asi-pfcg-list-table td:has(> input[type="checkbox"]) {
                width: 28px;
                text-align: center;
            }

            .asi-pfcg-bulk-select-all {
                display: inline-flex;
                align-items: center;
                gap: 6px;
                font-size: 0.78rem;
                color: #475569;
                white-space: nowrap;
                cursor: pointer;
            }

            .asi-pfcg-bulk-select-all input[type="checkbox"] {
                cursor: pointer;
            }

            .asi-pfcg-list-footer {
                margin-top: 8px;
                font-size: 0.78rem;
                font-weight: 700;
                color: var(--text-secondary);
            }

            .asi-pfcg-list-empty {
                padding: 14px 10px;
                font-size: 0.82rem;
                color: var(--text-secondary);
                text-align: center;
            }

            .asi-pfcg-status-pill {
                display: inline-flex;
                align-items: center;
                padding: 1px 7px;
                border-radius: 999px;
                font-size: 0.66rem;
                font-weight: 800;
                letter-spacing: 0.03em;
                text-transform: uppercase;
                white-space: nowrap;
            }

            .asi-pfcg-status-pill--ativo { background: rgba(22, 163, 74, 0.12); color: #16a34a; }
            .asi-pfcg-status-pill--futuro { background: rgba(37, 99, 235, 0.12); color: #2563eb; }
            .asi-pfcg-status-pill--expirado { background: rgba(220, 38, 38, 0.12); color: #dc2626; }
        `;
        document.head.appendChild(style);
    }

    function asiPfcgStatusPillHtml(status) {
        const normalized = String(status || '').toUpperCase();
        const cls = normalized === 'ATIVO' ? 'asi-pfcg-status-pill--ativo'
            : normalized === 'FUTURO' ? 'asi-pfcg-status-pill--futuro'
            : normalized === 'EXPIRADO' ? 'asi-pfcg-status-pill--expirado'
            : '';
        return `<span class="asi-pfcg-status-pill ${cls}">${escapeHtml(normalized || '-')}</span>`;
    }

    function asiBuildPfcgRoleCompositeNoteHtml(result) {
        if (!result || !result.is_composite) return '';
        const members = Array.isArray(result.composite_members) ? result.composite_members : [];
        return `<div class="asi-pfcg-result-note">Função composta — componentes considerados: ${escapeHtml(members.join(', '))}</div>`;
    }

    function asiBuildPfcgRoleWarningNoteHtml(result) {
        if (!result || !result.warning) return '';
        return `<div class="asi-pfcg-result-note">${escapeHtml(result.warning)}</div>`;
    }

    function asiBuildPfcgTransactionsResultHtml(result, roleName) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const role = result.role || roleName;
        const transactions = Array.isArray(result.transactions) ? result.transactions : [];
        const count = Number(result.count != null ? result.count : transactions.length);
        const bodyHtml = transactions.length
            ? transactions.map((item) => `
                <tr>
                    <td>${escapeHtml(item.tcode || '')}</td>
                    <td>${escapeHtml(item.description || '-')}</td>
                </tr>
            `).join('')
            : `<tr><td colspan="2" class="asi-pfcg-list-empty">Nenhuma transação encontrada para esta função.</td></tr>`;

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#16a34a;">✓ Foram encontradas ${count} transações na função.</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-field" style="margin-bottom:8px;">
                        <span class="asi-pfcg-result-label">Função</span>
                        <span class="asi-pfcg-result-value asi-pfcg-result-value--nowrap">${escapeHtml(role)}</span>
                    </div>
                    <div class="asi-pfcg-list-wrap">
                        <div class="asi-pfcg-list-scroll">
                            <table class="asi-pfcg-list-table">
                                <thead>
                                    <tr><th>Transação</th><th>Descrição</th></tr>
                                </thead>
                                <tbody>${bodyHtml}</tbody>
                            </table>
                        </div>
                        <div class="asi-pfcg-list-footer">Total: ${count} transações</div>
                    </div>
                    ${asiBuildPfcgRoleCompositeNoteHtml(result)}
                    ${asiBuildPfcgRoleWarningNoteHtml(result)}
                </div>
            </div>
        `;
    }

    function asiBuildPfcgUsersResultHtml(result, roleName) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const role = result.role || roleName;
        const users = Array.isArray(result.users) ? result.users : [];
        const count = Number(result.count != null ? result.count : users.length);
        const bodyHtml = users.length
            ? users.map((item) => `
                <tr>
                    <td>${escapeHtml(item.username || '')}</td>
                    <td>${escapeHtml(item.valid_from || '-')}</td>
                    <td>${escapeHtml(item.valid_to || '-')}</td>
                    <td>${asiPfcgStatusPillHtml(item.assignment_status)}</td>
                </tr>
            `).join('')
            : `<tr><td colspan="4" class="asi-pfcg-list-empty">Nenhum utilizador atribuído a esta função.</td></tr>`;

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#16a34a;">✓ Foram encontrados ${count} utilizadores atribuídos à função.</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-field" style="margin-bottom:8px;">
                        <span class="asi-pfcg-result-label">Função</span>
                        <span class="asi-pfcg-result-value asi-pfcg-result-value--nowrap">${escapeHtml(role)}</span>
                    </div>
                    <div class="asi-pfcg-list-wrap">
                        <div class="asi-pfcg-list-scroll">
                            <table class="asi-pfcg-list-table">
                                <thead>
                                    <tr><th>Utilizador</th><th>Válido de</th><th>Válido até</th><th>Estado</th></tr>
                                </thead>
                                <tbody>${bodyHtml}</tbody>
                            </table>
                        </div>
                        <div class="asi-pfcg-list-footer">Total: ${count} utilizadores</div>
                    </div>
                    ${asiBuildPfcgRoleCompositeNoteHtml(result)}
                    ${asiBuildPfcgRoleWarningNoteHtml(result)}
                </div>
            </div>
        `;
    }

    function asiBuildPfcgExcelProcessingHtml(fileName = '', message = 'A abrir o seletor de ficheiros Excel...') {
        return asiBuildStepChecklistHtml([
            { label: String(message || 'A processar ficheiro Excel...'), status: 'active' },
            { label: fileName ? `Ler ficheiro ${fileName}` : 'Ler e validar estrutura do Excel', status: 'pending' },
            { label: 'Apresentar pré-visualização', status: 'pending' },
        ]);
    }

    function asiBuildPfcgExcelSummaryHtml(summary) {
        if (!summary || typeof summary !== 'object') return '';
        const entries = Object.entries(summary).filter(([, value]) => value !== null && value !== undefined && String(value).trim() !== '');
        if (!entries.length) return '';
        return `
            <div class="asi-pfcg-excel-summary-grid">
                ${entries.map(([key, value]) => asiBuildPfcgExcelSummaryItem(key.replaceAll('_', ' '), value)).join('')}
            </div>
        `;
    }

    function asiBuildPfcgExcelWarningsHtml(items, title) {
        if (!Array.isArray(items) || !items.length) return '';
        return `
            <div style="margin-top:14px;">
                <div style="font-size:0.72rem;font-weight:700;letter-spacing:0.04em;text-transform:uppercase;color:var(--text-secondary);">${escapeHtml(title)}</div>
                <ul style="margin:8px 0 0 18px;padding:0;color:var(--text-primary);font-size:0.82rem;line-height:1.5;">
                    ${items.map((item) => `<li>${escapeHtml(String(item))}</li>`).join('')}
                </ul>
            </div>
        `;
    }

    function asiBuildPfcgExcelRowsHtml(rows) {
        if (!Array.isArray(rows) || !rows.length) return '';
        const groups = new Map();
        rows.forEach((row) => {
            const agrName = String(row?.AGR_NAME || '').trim() || 'SEM_NOME';
            if (!groups.has(agrName)) {
                groups.set(agrName, {
                    agrName,
                    text: String(row?.TEXT || '').trim(),
                    rows: [],
                    tcodes: []
                });
            }
            const group = groups.get(agrName);
            const tcode = String(row?.TCODE || '').trim();
            const text = String(row?.TEXT || '').trim();
            if (!group.text && text) group.text = text;
            if (tcode) group.tcodes.push(tcode);
            group.rows.push(row);
        });

        const groupCardsHtml = Array.from(groups.values()).map((group) => {
            const uniqueTcodes = Array.from(new Set(group.tcodes.filter(Boolean)));
            const visibleTcodes = uniqueTcodes.slice(0, 6);
            const hiddenCount = Math.max(uniqueTcodes.length - visibleTcodes.length, 0);
            return `
                <div style="height:100%;display:flex;flex-direction:column;padding:12px 12px 10px;border:1px solid rgba(148,163,184,0.18);border-radius:12px;background:linear-gradient(180deg,#ffffff 0%,#fbfdff 100%);box-shadow:0 1px 2px rgba(15,23,42,0.04);box-sizing:border-box;">
                    <div style="display:flex;align-items:flex-start;justify-content:space-between;gap:10px;flex-wrap:wrap;">
                        <div style="min-width:0;flex:1 1 auto;">
                            <div style="font-size:0.68rem;font-weight:800;letter-spacing:0.06em;text-transform:uppercase;color:var(--text-secondary);">Função Simples</div>
                            <div style="margin-top:3px;font-size:0.9rem;font-weight:800;line-height:1.18;color:var(--text-primary);word-break:break-word;">${escapeHtml(group.agrName)}</div>
                            ${group.text ? `<div style="margin-top:4px;font-size:0.76rem;line-height:1.35;color:var(--text-secondary);word-break:break-word;">${escapeHtml(group.text)}</div>` : ''}
                        </div>
                        <div style="text-align:right;min-width:82px;flex:0 0 auto;">
                            <div style="font-size:0.68rem;font-weight:800;letter-spacing:0.06em;text-transform:uppercase;color:var(--text-secondary);">Registos</div>
                            <div style="margin-top:4px;font-size:0.92rem;font-weight:800;color:var(--text-primary);">${group.rows.length}</div>
                        </div>
                    </div>
                    <div style="margin-top:auto;padding-top:10px;display:flex;flex-wrap:wrap;gap:6px;">
                        ${visibleTcodes.map((tcode) => `
                            <span style="display:inline-flex;align-items:center;padding:4px 8px;border-radius:999px;background:#eef2ff;border:1px solid rgba(59,130,246,0.18);font-size:0.72rem;font-weight:700;color:#1d4ed8;line-height:1.15;">${escapeHtml(tcode)}</span>
                        `).join('')}
                        ${hiddenCount > 0 ? `<span style="display:inline-flex;align-items:center;padding:4px 8px;border-radius:999px;background:#f8fafc;border:1px dashed rgba(148,163,184,0.55);font-size:0.72rem;font-weight:700;color:var(--text-secondary);line-height:1.15;">+${hiddenCount}</span>` : ''}
                    </div>
                </div>
            `;
        }).join('');

        return `
            <div style="margin-top:14px;padding-top:10px;border-top:1px solid rgba(148,163,184,0.2);">
                <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;">
                    <div style="font-size:0.72rem;font-weight:700;letter-spacing:0.04em;text-transform:uppercase;color:var(--text-secondary);">Linhas preenchidas</div>
                    <div style="font-size:0.78rem;color:var(--text-secondary);font-weight:600;">Total: ${rows.length}</div>
                </div>
                <div class="pfcg-create-grid">
                    ${groupCardsHtml}
                </div>
            </div>
        `;
    }

    function asiBuildPfcgExcelResultHtml(result, fileName) {
        asiEnsurePfcgResultStyles();
        const status = String(result?.status || '').toUpperCase();
        const roleInExcel = result?.role_in_excel || result?.role || '';
        const roleValue = result?.role || (result?.sheet === 'PFCG_CREATE' ? 'PFCG_CREATE' : (roleInExcel || 'N/D'));
        const heading = status === 'VALID'
            ? '✓ Ficheiro analisado com sucesso.'
            : 'Não é possível preparar a criação.';
        const accent = status === 'VALID' ? '#16a34a' : '#dc2626';
        const roleMatches = result?.role && roleInExcel && result.role !== roleInExcel
            ? `<div style="margin-top:10px;font-size:0.82rem;color:#f59e0b;font-weight:600;">O Perfil informado no Excel não corresponde ao Perfil analisado em PRD.</div>`
            : '';
        const description = result?.description
            ? `<div class="asi-pfcg-excel-summary-note"><strong>Descrição:</strong> ${escapeHtml(String(result.description))}</div>`
            : '';
        const sheet = result?.sheet
            ? `<div class="asi-pfcg-excel-summary-note"><strong>Sheet:</strong> ${escapeHtml(String(result.sheet))}</div>`
            : '';
        const summaryHtml = asiBuildPfcgExcelSummaryHtml(result?.summary);
        const warningsHtml = asiBuildPfcgExcelWarningsHtml(result?.warnings || [], 'Avisos');
        const errorsHtml = status === 'VALID'
            ? ''
            : asiBuildPfcgExcelWarningsHtml(result?.errors || [], 'Problemas encontrados');
        const rowsHtml = result?.sheet === 'PFCG_CREATE'
            ? asiBuildPfcgExcelRowsHtml(result?.filled_rows || [])
            : '';
        const finalNote = status === 'VALID'
            ? (result?.sheet === 'PFCG_CREATE'
                ? `<div style="margin-top:14px;font-size:0.84rem;color:var(--text-secondary);font-weight:600;">Os registos da sheet PFCG_CREATE foram carregados para revisão.</div>`
                : `<div style="margin-top:14px;font-size:0.84rem;color:var(--text-secondary);font-weight:600;">O Perfil está pronto para preparação da execução.</div>`)
            : '';

        return `
            <div>
                <div style="display:flex;align-items:center;gap:8px;font-weight:700;color:${accent};">${heading}</div>
                <div style="margin-top:12px;padding-top:10px;border-top:1px solid rgba(148,163,184,0.2);">
                ${description}
                <div class="asi-pfcg-excel-summary-grid">
                    ${asiBuildPfcgExcelSummaryItem('Perfil', roleValue)}
                    ${asiBuildPfcgExcelSummaryItem('Ficheiro', fileName)}
                    ${asiBuildPfcgExcelSummaryItem('Sistema', result?.system)}
                        ${asiBuildPfcgExcelSummaryItem('Cliente', result?.client)}
                    </div>
                    ${sheet}
                </div>
                ${roleMatches}
                ${summaryHtml}
                ${warningsHtml}
                ${errorsHtml}
                ${finalNote}
                ${rowsHtml}
            </div>
        `;
    }

    function asiUpdateMessage(messageId, updates = {}) {
        const messageIndex = asiChatHistory.findIndex((msg) => msg.id === messageId);
        if (messageIndex === -1) return null;
        asiChatHistory[messageIndex] = {
            ...asiChatHistory[messageIndex],
            ...updates
        };
        asiRenderMessages();
        return asiChatHistory[messageIndex];
    }

    function asiScrollToBottom() {
        const { messages } = asiGetElements();
        if (!messages) return;
        if (typeof messages.scrollTo === 'function') {
            messages.scrollTo({
                top: messages.scrollHeight,
                behavior: 'smooth'
            });
            return;
        }
        messages.scrollTop = messages.scrollHeight;
    }

    function asiScrollToBottomAfterPaint() {
        if (typeof window.requestAnimationFrame === 'function') {
            window.requestAnimationFrame(() => {
                asiScrollToBottom();
                window.requestAnimationFrame(() => asiScrollToBottom());
            });
            return;
        }

        setTimeout(() => asiScrollToBottom(), 0);
    }

    function asiAutoResizeInput() {
        const { input } = asiGetElements();
        if (!input) return;
        const maxHeight = 160;
        input.style.height = 'auto';
        const nextHeight = Math.min(input.scrollHeight, maxHeight);
        input.style.height = `${nextHeight}px`;
        input.style.overflowY = input.scrollHeight > maxHeight ? 'auto' : 'hidden';
    }

    function asiUpdateComposerState() {
        const { input, send } = asiGetElements();
        if (!input || !send) return;
        input.placeholder = asiGetComposerPlaceholder();
        input.disabled = Boolean(asiConversationState.isBusy);
        send.disabled = Boolean(asiConversationState.isBusy) || !input.value.trim();
        asiAutoResizeInput();
    }

    function asiGetFiFlowLabel(workflow) {
        return String(workflow || '').trim().toLowerCase() === 'f110_default_document'
            ? 'Execução F110'
            : 'Documento FI';
    }

    function asiGetFiFlowTone(workflow) {
        return String(workflow || '').trim().toLowerCase() === 'f110_default_document'
            ? 'rgba(16,185,129,0.20)'
            : 'rgba(59,130,246,0.18)';
    }

    function asiGetFiContextModel() {
        const selectedWorkflow = String(asiConversationState.selectedFiWorkflow || '').trim().toLowerCase();
        const lastWorkflow = String(asiConversationState.lastFiDocumentWorkflow || '').trim().toLowerCase();
        const workflow = selectedWorkflow || lastWorkflow;
        const flowLabel = asiGetFiFlowLabel(workflow);
        const environment = String(asiConversationState.selectedFiEnvironment || asiConversationState.lastFiDocumentEnvironment || '').trim().toUpperCase();
        const branch = asiNormalizeFiBranch(asiConversationState.selectedFiBranch || asiConversationState.lastFiDocumentBranch || '');
        const branchLabel = branch === 'fornecedor'
            ? 'Fornecedor'
            : branch === 'razao'
                ? 'Razão'
                : branch === 'cliente'
                    ? 'Cliente'
                    : '';
        const documentNumber = String(asiConversationState.lastFiDocumentNumber || '').trim();
        const hasContext = Boolean(workflow || environment || branchLabel || documentNumber);
        return {
            workflow,
            flowLabel,
            environment,
            branchLabel,
            documentNumber,
            hasContext,
            tone: asiGetFiFlowTone(workflow),
        };
    }

    function asiBuildMessageAvatar(isUser) {
        if (isUser) {
            return `<span class="agent-salsa-avatar agent-salsa-avatar--user" aria-hidden="true" title="Utilizador">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
                    <circle cx="12" cy="8.5" r="3.6"></circle>
                    <path d="M5.5 19.2c1.2-3.1 3.7-4.7 6.5-4.7s5.3 1.6 6.5 4.7"></path>
                </svg>
            </span>`;
        }
        return `<span class="agent-salsa-avatar agent-salsa-avatar--agent" aria-hidden="true" title="Agente Salsa IT">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
                <rect x="7" y="7" width="10" height="10" rx="3"></rect>
                <path d="M12 3v2.5"></path>
                <path d="M12 18.5V21"></path>
                <path d="M6.5 12H4"></path>
                <path d="M20 12h-2.5"></path>
                <circle cx="10" cy="11" r="0.9" fill="currentColor" stroke="none"></circle>
                <circle cx="14" cy="11" r="0.9" fill="currentColor" stroke="none"></circle>
                <path d="M10 14c.6.45 1.27.67 2 .67s1.4-.22 2-.67"></path>
            </svg>
        </span>`;
    }

    function asiRenderMessages() {
        const { messages } = asiGetElements();
        if (!messages) return;

        messages.innerHTML = asiChatHistory.map((msg) => {
            const isUser = msg.role === 'user';
            const wrapperClass = isUser
                ? 'agent-salsa-message agent-salsa-message-user'
                : `agent-salsa-message agent-salsa-message-assistant${msg.wide ? ' agent-salsa-message--wide' : ''}`;
            const bubbleClass = isUser
                ? 'chat-msg-bubble chat-msg-user'
                : `chat-msg-bubble chat-msg-bot${msg.wide ? ' chat-msg-bubble--pfcg' : ''}${msg.bubbleClassName ? ` ${msg.bubbleClassName}` : ''}`;
            const label = isUser ? 'Utilizador' : 'Assistente';
            const avatarHtml = asiBuildMessageAvatar(isUser);
            const breadcrumbHtml = !isUser && Array.isArray(msg.breadcrumb) && msg.breadcrumb.length > 0
                ? `<p class="agent-salsa-message-breadcrumb">${escapeHtml(msg.breadcrumb.join(' > '))}</p>`
                : '';

            if (!isUser && (msg.isThinkingOnly || msg.isThinking)) {
                const steps = Array.isArray(msg.processingSteps) && msg.processingSteps.length > 0
                    ? msg.processingSteps
                    : asiGetStepsForAction(
                        (Array.isArray(msg.breadcrumb) && msg.breadcrumb[msg.breadcrumb.length - 1]) || '',
                        (Array.isArray(msg.breadcrumb) && msg.breadcrumb[msg.breadcrumb.length - 1]) || '',
                        0
                    );
                return `
                    <div class="${wrapperClass}">
                        <div class="agent-salsa-message-row">
                            ${avatarHtml}
                            <div class="agent-salsa-message-body">
                                ${breadcrumbHtml}
                                <p class="agent-salsa-message-label">${label}</p>
                                ${asiBuildStepChecklistHtml(steps)}
                            </div>
                        </div>
                    </div>
                `;
            }

            const bubbleContent = msg.html
                ? msg.html
                : escapeHtml(msg.text).replace(/\n/g, '<br>');
            const belowBubbleHtml = !isUser && msg.isProcessing && typeof msg.belowBubbleHtml === 'string'
                ? msg.belowBubbleHtml
                : '';
            const actionsHtml = !isUser && Array.isArray(msg.actions) && msg.actions.length > 0
                ? `<div class="agent-salsa-quick-actions-stack">${asiRenderQuickActionButtons(msg.actions, msg.actionLevel || 0, msg.parentActionId || '', msg.selectionGroupKey || '__root__')}</div>`
                : '';

            if (isUser) {
                return `
                    <div class="${wrapperClass}">
                        <div class="agent-salsa-message-row agent-salsa-message-row--user">
                            <div class="agent-salsa-message-body agent-salsa-message-body--user">
                                <p class="agent-salsa-message-label">${label}</p>
                                <div class="${bubbleClass}">${bubbleContent}</div>
                            </div>
                            ${avatarHtml}
                        </div>
                    </div>
                `;
            }

            return `
                <div class="${wrapperClass}">
                    <div class="agent-salsa-message-row">
                        ${avatarHtml}
                        <div class="agent-salsa-message-body">
                            ${breadcrumbHtml}
                            <p class="agent-salsa-message-label">${label}</p>
                            <div class="${bubbleClass}">${bubbleContent}</div>
                            ${belowBubbleHtml}
                            ${actionsHtml}
                        </div>
                    </div>
                </div>
            `;
        }).join('');

        asiScrollToBottomAfterPaint();
    }

    function asiAppendMessage(message) {
        if (message && message.role === 'assistant'
            && (!Array.isArray(message.breadcrumb) || message.breadcrumb.length === 0)) {
            const activeBreadcrumb = asiBuildBreadcrumbTrail();
            const previousAssistant = [...asiChatHistory]
                .reverse()
                .find((item) => item && item.role === 'assistant'
                    && Array.isArray(item.breadcrumb) && item.breadcrumb.length > 0);
            message.breadcrumb = activeBreadcrumb.length > 0
                ? activeBreadcrumb
                : (previousAssistant ? previousAssistant.breadcrumb.slice() : []);
        }
        asiChatHistory.push(message);
        asiRenderMessages();
    }

    function asiResetPfcgInteraction(options = {}) {
        asiStopPfcgPolling();
        asiConversationState = {
            ...asiConversationState,
            awaitingInput: options.awaitingInput || '',
            pendingJobId: '',
            pendingRoleName: '',
            pendingMessageId: '',
            pendingExcelSelectionJobId: '',
            pendingExcelAnalyzeJobId: '',
            pendingExcelMessageId: '',
            pendingExcelFileName: '',
            isBusy: false
        };
        asiUpdateComposerState();
    }

    async function asiStartPfcgPolling(jobId, roleName, messageId) {
        const startedAt = Date.now();

        asiStopPfcgPolling();
        asiPfcgPollingTimer = setInterval(async () => {
            if (asiPfcgPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'A análise está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A análise está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                return;
            }

            asiPfcgPollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/analyze/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: {
                        'Accept': 'application/json'
                    }
                });
                const data = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }

                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a análise do Perfil de Autorização em PRD.',
                        html: asiBuildPfcgErrorHtml(
                            'Não foi possível concluir a análise do Perfil de Autorização em PRD.',
                            data.message || ''
                        ),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : null;
                if (!result || result.ok !== true) {
                    const safeDetail = result && typeof result.message === 'string' ? result.message : '';
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a análise do Perfil de Autorização em PRD.',
                        html: asiBuildPfcgErrorHtml(
                            'Não foi possível concluir a análise do Perfil de Autorização em PRD.',
                            safeDetail
                        ),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }

                const normalizedResult = {
                    ...result,
                    role: result.role || roleName
                };
                asiLastAnalyzedPfcgRole = normalizedResult.role;
                const isExisting = normalizedResult.status === 'EXISTE';
                asiUpdateMessage(messageId, {
                    text: isExisting
                        ? 'A função já existe em PRD.'
                        : 'A função não existe em PRD.',
                    html: asiBuildPfcgSuccessHtml(normalizedResult),
                    isProcessing: false,
                    wide: true,
                    actions: isExisting ? ASI_PFCG_ROLE_RESULT_ACTIONS : [],
                    actionLevel: 0,
                    parentActionId: '',
                    selectionGroupKey: '__pfcg_role_result__'
                });
                if (isExisting) {
                    asiPfcgRoleState = {
                        role: normalizedResult.role,
                        description: normalizedResult.description,
                        language: normalizedResult.language,
                        system: normalizedResult.system,
                        client: normalizedResult.client
                    };
                } else {
                    asiPfcgRoleState = null;
                    // Veio do menu "O que deseja analisar?" (Nome da Função) e não encontrou
                    // a função: volta a mostrar esse menu para o utilizador escolher outra opção.
                    if (asiConversationState.actionId === 'pfcg-role-analyze-funcao-individual') {
                        const parentNode = asiFindQuickAction('pfcg-role-analyze', salsaAgentActions);
                        const children = parentNode && Array.isArray(parentNode.children) ? parentNode.children : [];
                        asiAppendMessage(asiCreateMessage(
                            'assistant',
                            (parentNode && parentNode.followupText) || 'O que deseja analisar?',
                            {
                                actions: children,
                                actionLevel: 2,
                                parentActionId: 'pfcg-role-analyze',
                                selectionGroupKey: 'pfcg-role-analyze'
                            }
                        ));
                    }
                }
                asiResetPfcgInteraction();
            } catch (error) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'Não foi possível concluir a análise do Perfil de Autorização em PRD.',
                    html: asiBuildPfcgErrorHtml(
                        'Não foi possível concluir a análise do Perfil de Autorização em PRD.'
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
            } finally {
                asiPfcgPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiStartPfcgAnalysis(roleName) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const pendingExcelSelectionJobId = String(asiConversationState.pendingExcelSelectionJobId || '').trim();
        const pendingExcelFileName = String(asiConversationState.pendingExcelFileName || '').trim();
        const pendingExcelMessageId = String(asiConversationState.pendingExcelMessageId || '').trim();

        if (pendingExcelSelectionJobId && pendingExcelFileName && pendingExcelMessageId) {
            asiConversationState = {
                ...asiConversationState,
                awaitingInput: '',
                pendingRoleName: roleName,
                lastPfcgRoleName: roleName,
                isBusy: true
            };
            asiUpdateComposerState();
            await asiStartPfcgCreateExcelAnalysis(
                roleName,
                pendingExcelSelectionJobId,
                pendingExcelFileName,
                pendingExcelMessageId
            );
            return;
        }

        const processingMessage = asiCreateMessage('assistant', `A analisar ${roleName} no SAP ${asiPfcgSystem}...`, {
            html: asiBuildPfcgProcessingHtml(roleName),
            isProcessing: true
        });

        asiAppendMessage(processingMessage);
        asiConversationState = {
            ...asiConversationState,
            awaitingInput: '',
            pendingRoleName: roleName,
            pendingMessageId: processingMessage.id,
            pendingJobId: '',
            lastPfcgRoleName: roleName,
            isBusy: true
        };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/analyze', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({
                    role_name: roleName,
                    system: asiPfcgSystem
                })
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                const detail = data && typeof data.detail === 'string' ? data.detail : '';
                if (response.status === 400) {
                    asiUpdateMessage(processingMessage.id, {
                        text: ASI_PFCG_INVALID_MESSAGE,
                        html: asiBuildPfcgErrorHtml(
                            'O nome do Perfil de Autorização contém caracteres inválidos.',
                            'Utilize apenas letras, números, "_", "-", "/" ou ":".'
                        ),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction({
                        awaitingInput: ASI_PFCG_AWAITING_INPUT
                    });
                    if (input) input.focus();
                    return;
                }
                throw new Error(detail || `Erro HTTP ${response.status}`);
            }

            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            asiConversationState = {
                ...asiConversationState,
                pendingJobId: jobId,
                pendingRoleName: roleName,
                pendingMessageId: processingMessage.id,
                lastPfcgRoleName: roleName,
                isBusy: true
            };
            asiUpdateComposerState();
            await asiStartPfcgPolling(jobId, roleName, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: 'Não foi possível concluir a análise do Perfil de Autorização em PRD.',
                html: asiBuildPfcgErrorHtml(
                    'Não foi possível concluir a análise do Perfil de Autorização em PRD.'
                ),
                isProcessing: false
            });
            asiResetPfcgInteraction();
            if (input) input.focus();
        }
    }

    function asiBuildPfcgTransactionRolesResultHtml(result) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const tcode = String(result.tcode || '');
        const tcodeDesc = result.tcode_description ? ` — ${escapeHtml(result.tcode_description)}` : '';
        const roles = Array.isArray(result.roles) ? result.roles : [];
        const count = Number(result.count != null ? result.count : roles.length);
        const sys = escapeHtml(result.system || 'PRD');
        const heading = count > 0
            ? `✓ A transação ${escapeHtml(tcode)} está em ${count} função(ões) Z* em ${sys}.`
            : `A transação ${escapeHtml(tcode)} não está em nenhuma função Z* em ${sys}.`;
        const bodyHtml = roles.length
            ? roles.map((item) => {
                const parents = Array.isArray(item.composite_parents) ? item.composite_parents : [];
                const via = parents.length
                    ? `Composta: ${parents.map((p) => escapeHtml(p)).join(', ')}`
                    : 'Direta';
                return `
                    <tr>
                        <td>${escapeHtml(item.role || '')}</td>
                        <td>${escapeHtml(item.description || '-')}</td>
                        <td>${via}</td>
                    </tr>
                `;
            }).join('')
            : `<tr><td colspan="3" class="asi-pfcg-list-empty">Nenhuma função encontrada.</td></tr>`;

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${count > 0 ? '#16a34a' : '#b45309'};">${heading}</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-field" style="margin-bottom:8px;">
                        <span class="asi-pfcg-result-label">Transação</span>
                        <span class="asi-pfcg-result-value asi-pfcg-result-value--nowrap">${escapeHtml(tcode)}${tcodeDesc}</span>
                    </div>
                    <div class="asi-pfcg-list-wrap">
                        <div class="asi-pfcg-list-scroll">
                            <table class="asi-pfcg-list-table">
                                <thead>
                                    <tr><th>Função</th><th>Descrição</th><th>Atribuição</th></tr>
                                </thead>
                                <tbody>${bodyHtml}</tbody>
                            </table>
                        </div>
                        <div class="asi-pfcg-list-footer">Total: ${count} função(ões)</div>
                    </div>
                    ${asiBuildPfcgRoleWarningNoteHtml(result)}
                </div>
            </div>
        `;
    }

    async function asiPollPfcgTransactionRoles(jobId, tcode, messageId) {
        const startedAt = Date.now();
        asiStopPfcgPolling();
        asiPfcgPollingTimer = setInterval(async () => {
            if (asiPfcgPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'A análise da transação está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A análise da transação está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                return;
            }

            asiPfcgPollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/transaction/roles/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));
                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }
                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a análise da transação em PRD.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise da transação em PRD.', data.message || ''),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : null;
                if (!result || result.ok !== true) {
                    const detail = result && typeof result.message === 'string' ? result.message : '';
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a análise da transação em PRD.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise da transação em PRD.', detail),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }

                asiUpdateMessage(messageId, {
                    text: `Funções da transação ${tcode}.`,
                    html: asiBuildPfcgTransactionRolesResultHtml(result),
                    isProcessing: false,
                    wide: true,
                    ...asiPostResultMenu()
                });
                asiResetPfcgInteraction();
            } catch (error) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'Não foi possível concluir a análise da transação em PRD.',
                    html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise da transação em PRD.'),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
            } finally {
                asiPfcgPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiStartPfcgTransactionRoles(tcode) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const processingText = `A procurar as funções com a transação ${tcode} em SAP ${asiPfcgSystem}...`;
        const processingMessage = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/transaction/roles', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ tcode, system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }
            await asiPollPfcgTransactionRoles(jobId, tcode, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: 'Não foi possível iniciar a análise da transação.',
                html: asiBuildPfcgErrorHtml('Não foi possível iniciar a análise da transação.', error.message || ''),
                isProcessing: false
            });
            asiResetPfcgInteraction();
            if (input) input.focus();
        }
    }

    function asiBuildPfcgObjectRolesResultHtml(result) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const obj = String(result.auth_object || '');
        const objDesc = result.auth_object_text ? ` — ${escapeHtml(result.auth_object_text)}` : '';
        const roles = Array.isArray(result.roles) ? result.roles : [];
        const count = Number(result.count != null ? result.count : roles.length);
        const sys = escapeHtml(result.system || 'PRD');
        const heading = count > 0
            ? `✓ O objeto ${escapeHtml(obj)} está em ${count} função(ões) Z* em ${sys}.`
            : `O objeto ${escapeHtml(obj)} não está em nenhuma função Z* em ${sys}.`;
        const bodyHtml = roles.length
            ? roles.map((item) => {
                const parents = Array.isArray(item.composite_parents) ? item.composite_parents : [];
                const via = parents.length
                    ? `Composta: ${parents.map((p) => escapeHtml(p)).join(', ')}`
                    : 'Direta';
                return `
                    <tr>
                        <td>${escapeHtml(item.role || '')}</td>
                        <td>${escapeHtml(item.description || '-')}</td>
                        <td>${via}</td>
                    </tr>
                `;
            }).join('')
            : `<tr><td colspan="3" class="asi-pfcg-list-empty">Nenhuma função encontrada.</td></tr>`;

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${count > 0 ? '#16a34a' : '#b45309'};">${heading}</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-field" style="margin-bottom:8px;">
                        <span class="asi-pfcg-result-label">Objeto</span>
                        <span class="asi-pfcg-result-value asi-pfcg-result-value--nowrap">${escapeHtml(obj)}${objDesc}</span>
                    </div>
                    <div class="asi-pfcg-list-wrap">
                        <div class="asi-pfcg-list-scroll">
                            <table class="asi-pfcg-list-table">
                                <thead>
                                    <tr><th>Função</th><th>Descrição</th><th>Atribuição</th></tr>
                                </thead>
                                <tbody>${bodyHtml}</tbody>
                            </table>
                        </div>
                        <div class="asi-pfcg-list-footer">Total: ${count} função(ões)</div>
                    </div>
                    ${asiBuildPfcgRoleWarningNoteHtml(result)}
                </div>
            </div>
        `;
    }

    async function asiPollPfcgObjectRoles(jobId, authObject, messageId) {
        const startedAt = Date.now();
        asiStopPfcgPolling();
        asiPfcgPollingTimer = setInterval(async () => {
            if (asiPfcgPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'A análise do objeto de autorização está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A análise do objeto de autorização está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                return;
            }

            asiPfcgPollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/object/roles/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));
                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }
                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a análise do objeto de autorização em PRD.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise do objeto de autorização em PRD.', data.message || ''),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : null;
                if (!result || result.ok !== true) {
                    const detail = result && typeof result.message === 'string' ? result.message : '';
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a análise do objeto de autorização em PRD.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise do objeto de autorização em PRD.', detail),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }

                asiUpdateMessage(messageId, {
                    text: `Funções com o objeto ${authObject}.`,
                    html: asiBuildPfcgObjectRolesResultHtml(result),
                    isProcessing: false,
                    wide: true,
                    ...asiPostResultMenu()
                });
                asiResetPfcgInteraction();
            } catch (error) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'Não foi possível concluir a análise do objeto de autorização em PRD.',
                    html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise do objeto de autorização em PRD.'),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
            } finally {
                asiPfcgPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiStartPfcgObjectRoles(authObject) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const processingText = `A procurar as funções com o objeto ${authObject} em SAP ${asiPfcgSystem}...`;
        const processingMessage = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/object/roles', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ auth_object: authObject, system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }
            await asiPollPfcgObjectRoles(jobId, authObject, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: 'Não foi possível iniciar a análise do objeto de autorização.',
                html: asiBuildPfcgErrorHtml('Não foi possível iniciar a análise do objeto de autorização.', error.message || ''),
                isProcessing: false
            });
            asiResetPfcgInteraction();
            if (input) input.focus();
        }
    }

    function asiPfcgAssignmentBadge(status) {
        const s = String(status || '').toUpperCase();
        const color = s === 'ATIVO' ? '#16a34a' : (s === 'FUTURO' ? '#2563eb' : '#b45309');
        return `<span style="color:${color};font-weight:600;">${escapeHtml(s || '-')}</span>`;
    }

    function asiBuildPfcgUserRolesResultHtml(result) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const user = String(result.username || '');
        const roles = Array.isArray(result.roles) ? result.roles : [];
        const count = Number(result.count != null ? result.count : roles.length);
        const sys = escapeHtml(result.system || 'PRD');
        const heading = count > 0
            ? `✓ O utilizador ${escapeHtml(user)} tem ${count} função(ões) atribuída(s) em ${sys}.`
            : `O utilizador ${escapeHtml(user)} não tem funções atribuídas em ${sys}.`;
        const bodyHtml = roles.length
            ? roles.map((item) => {
                const validity = (item.valid_from || item.valid_to)
                    ? `${escapeHtml(item.valid_from || '?')} — ${escapeHtml(item.valid_to || '?')}`
                    : '-';
                return `
                    <tr>
                        <td>${escapeHtml(item.role || '')}</td>
                        <td>${escapeHtml(item.description || '-')}</td>
                        <td>${validity}</td>
                        <td>${asiPfcgAssignmentBadge(item.assignment_status)}</td>
                    </tr>
                `;
            }).join('')
            : `<tr><td colspan="4" class="asi-pfcg-list-empty">Nenhuma função encontrada.</td></tr>`;

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${count > 0 ? '#16a34a' : '#b45309'};">${heading}</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-field" style="margin-bottom:8px;">
                        <span class="asi-pfcg-result-label">Utilizador</span>
                        <span class="asi-pfcg-result-value asi-pfcg-result-value--nowrap">${escapeHtml(user)}</span>
                    </div>
                    <div class="asi-pfcg-list-wrap">
                        <div class="asi-pfcg-list-scroll">
                            <table class="asi-pfcg-list-table">
                                <thead>
                                    <tr><th>Função</th><th>Descrição</th><th>Validade</th><th>Estado</th></tr>
                                </thead>
                                <tbody>${bodyHtml}</tbody>
                            </table>
                        </div>
                        <div class="asi-pfcg-list-footer">Total: ${count} função(ões)</div>
                    </div>
                    ${asiBuildPfcgRoleWarningNoteHtml(result)}
                </div>
            </div>
        `;
    }

    async function asiPollPfcgUserRoles(jobId, username, messageId) {
        const startedAt = Date.now();
        asiStopPfcgPolling();
        asiPfcgPollingTimer = setInterval(async () => {
            if (asiPfcgPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'A análise do utilizador está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A análise do utilizador está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                return;
            }

            asiPfcgPollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/user/roles/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));
                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }
                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a análise do utilizador em PRD.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise do utilizador em PRD.', data.message || ''),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : null;
                if (!result || result.ok !== true) {
                    const detail = result && typeof result.message === 'string' ? result.message : '';
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a análise do utilizador em PRD.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise do utilizador em PRD.', detail),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }

                asiUpdateMessage(messageId, {
                    text: `Funções do utilizador ${username}.`,
                    html: asiBuildPfcgUserRolesResultHtml(result),
                    isProcessing: false,
                    wide: true,
                    ...asiPostResultMenu()
                });
                asiResetPfcgInteraction();
            } catch (error) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'Não foi possível concluir a análise do utilizador em PRD.',
                    html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise do utilizador em PRD.'),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
            } finally {
                asiPfcgPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiStartPfcgUserRoles(username) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const processingText = `A procurar as funções do utilizador ${username} em SAP ${asiPfcgSystem}...`;
        const processingMessage = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/user/roles', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ username, system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }
            await asiPollPfcgUserRoles(jobId, username, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: 'Não foi possível iniciar a análise do utilizador.',
                html: asiBuildPfcgErrorHtml('Não foi possível iniciar a análise do utilizador.', error.message || ''),
                isProcessing: false
            });
            asiResetPfcgInteraction();
            if (input) input.focus();
        }
    }

    function asiBuildUserDataResultHtml(result) {
        asiEnsurePfcgResultStyles();
        const user = String(result.username || '');
        const sys = escapeHtml(result.system || asiPfcgSystem);
        const kindLabel = result.kind === 'master' ? 'Dados Mestre' : (result.kind === 'personal' ? 'Dados Pessoais' : 'Utilizador');
        const fields = Array.isArray(result.fields) ? result.fields : [];
        const heading = fields.length
            ? `✓ ${kindLabel} de ${escapeHtml(user)} em ${sys}.`
            : `Sem dados (${kindLabel}) para ${escapeHtml(user)} em ${sys}.`;
        const rows = fields.length
            ? fields.map((f) => `
                <div class="asi-pfcg-result-field">
                    <span class="asi-pfcg-result-label">${escapeHtml(f.label || '')}</span>
                    <span class="asi-pfcg-result-value">${escapeHtml(f.value || '-')}</span>
                </div>
            `).join('')
            : `<div class="asi-pfcg-result-field"><span class="asi-pfcg-result-value">Utilizador não encontrado ou sem dados.</span></div>`;

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${fields.length ? '#16a34a' : '#b45309'};">${heading}</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">${rows}</div>
                    ${asiBuildPfcgRoleWarningNoteHtml(result)}
                </div>
            </div>
        `;
    }

    async function asiPollUserData(jobId, username, kind, messageId) {
        const startedAt = Date.now();
        asiStopPfcgPolling();
        asiPfcgPollingTimer = setInterval(async () => {
            if (asiPfcgPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'A análise do utilizador está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A análise do utilizador está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                return;
            }

            asiPfcgPollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/user/data/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));
                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }
                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a análise do utilizador.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise do utilizador.', data.message || ''),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : null;
                if (!result || result.ok !== true) {
                    const detail = result && typeof result.message === 'string' ? result.message : '';
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a análise do utilizador.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise do utilizador.', detail),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }

                asiUpdateMessage(messageId, {
                    text: `Dados do utilizador ${username}.`,
                    html: asiBuildUserDataResultHtml(result),
                    isProcessing: false,
                    wide: true,
                    ...asiPostResultMenu()
                });
                asiResetPfcgInteraction();
            } catch (error) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'Não foi possível concluir a análise do utilizador.',
                    html: asiBuildPfcgErrorHtml('Não foi possível concluir a análise do utilizador.'),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
            } finally {
                asiPfcgPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiStartUserData(username, kind) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const label = kind === 'master' ? 'os dados mestre' : 'os dados pessoais';
        const processingText = `A consultar ${label} do utilizador ${username} em SAP ${asiPfcgSystem}...`;
        const processingMessage = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/user/data', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ username, kind, system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }
            await asiPollUserData(jobId, username, kind, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: 'Não foi possível iniciar a análise do utilizador.',
                html: asiBuildPfcgErrorHtml('Não foi possível iniciar a análise do utilizador.', error.message || ''),
                isProcessing: false
            });
            asiResetPfcgInteraction();
            if (input) input.focus();
        }
    }

    function asiBuildUserSearchResultHtml(result) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const q = escapeHtml(result.query || '');
        const sys = escapeHtml(result.system || asiPfcgSystem);
        const users = Array.isArray(result.users) ? result.users : [];
        const count = Number(result.count != null ? result.count : users.length);
        const heading = count > 0
            ? `✓ ${count} utilizador(es) encontrado(s) para "${q}" em ${sys}.`
            : `Nenhum utilizador encontrado para "${q}" em ${sys}.`;
        const body = users.length
            ? users.map((u) => {
                const bname = escapeHtml(u.username || '');
                const fullName = escapeHtml(u.full_name || '-');
                const email = escapeHtml(u.email || '');
                const emailHtml = email ? `<div style="font-size:0.75rem;color:var(--text-secondary);">${email}</div>` : '';
                return `
                    <tr>
                        <td>
                            <div><strong>${fullName}</strong></div>
                            ${emailHtml}
                        </td>
                        <td style="font-family:monospace;font-weight:600;">${bname}</td>
                        <td style="text-align:right;">
                            <button type="button" class="btn btn-sm btn-primary asi-btn-pick-user" data-username="${bname}" style="padding:4px 10px;font-size:0.75rem;">
                                Selecionar
                            </button>
                        </td>
                    </tr>
                `;
            }).join('')
            : `<tr><td colspan="3" class="asi-pfcg-list-empty">Sem resultados.</td></tr>`;
        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${count > 0 ? '#16a34a' : '#b45309'};">${heading}</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-list-wrap">
                        <div class="asi-pfcg-list-scroll">
                            <table class="asi-pfcg-list-table">
                                <thead><tr><th>Colaborador</th><th>User SAP</th><th>Ação</th></tr></thead>
                                <tbody>${body}</tbody>
                            </table>
                        </div>
                        <div class="asi-pfcg-list-footer">Total: ${count}</div>
                    </div>
                    ${asiBuildPfcgRoleWarningNoteHtml(result)}
                </div>
            </div>
        `;
    }

    async function asiPollUserSearch(jobId, query, messageId, searchType = 'name') {
        const startedAt = Date.now();
        asiStopPfcgPolling();
        asiPfcgPollingTimer = setInterval(async () => {
            if (asiPfcgPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'A pesquisa de utilizadores está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A pesquisa de utilizadores está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                return;
            }
            asiPfcgPollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/user/search/${encodeURIComponent(jobId)}`, {
                    method: 'GET', headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));
                if (!response.ok) throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                if (data.state === 'pending' || data.state === 'running') return;

                asiStopPfcgPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a pesquisa de utilizadores.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a pesquisa de utilizadores.', data.message || ''),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }
                const result = data && typeof data.result === 'object' ? data.result : null;
                if (!result || result.ok !== true) {
                    const detail = result && typeof result.message === 'string' ? result.message : '';
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a pesquisa de utilizadores.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a pesquisa de utilizadores.', detail),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }
                asiUpdateMessage(messageId, {
                    text: `Resultados da pesquisa "${query}".`,
                    html: asiBuildUserSearchResultHtml(result),
                    isProcessing: false,
                    wide: true,
                    ...asiPostResultMenu()
                });
                asiResetPfcgInteraction();
            } catch (error) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'Não foi possível concluir a pesquisa de utilizadores.',
                    html: asiBuildPfcgErrorHtml('Não foi possível concluir a pesquisa de utilizadores.'),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
            } finally {
                asiPfcgPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiStartUserSearch(query, searchType = 'name') {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const typeLabel = searchType === 'email' ? 'email' : searchType === 'username' ? 'user SAP' : 'nome';
        const processingText = `A pesquisar utilizadores por ${typeLabel} "${query}" em SAP ${asiPfcgSystem}...`;
        const processingMessage = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();
        try {
            const response = await fetch('/api/salsa-it-agent/user/search', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ query, search_type: searchType, system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) throw new Error('Resposta do backend sem job_id.');
            await asiPollUserSearch(jobId, query, processingMessage.id, searchType);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: 'Não foi possível iniciar a pesquisa de utilizadores.',
                html: asiBuildPfcgErrorHtml('Não foi possível iniciar a pesquisa de utilizadores.', error.message || ''),
                isProcessing: false
            });
            asiResetPfcgInteraction();
            if (input) input.focus();
        }
    }

    function asiPresentUserSearchOptions(targetActionId, customTitle = null) {
        asiConversationState = {
            ...asiConversationState,
            userSearchTargetAction: targetActionId || 'user-individual-password',
            awaitingInput: '',
            isBusy: false
        };
        const title = customTitle || 'Como deseja pesquisar o utilizador?';
        asiAppendMessage(asiCreateMessage('assistant', title, {
            breadcrumb: asiBuildQuickActionBreadcrumb('cua-add-individual', [asiPfcgSystem, 'Pesquisar utilizador']),
            actions: [
                { id: 'user-search-by-username', label: 'User SAP', icon: 'authorization' },
                { id: 'user-search-by-name', label: 'Nome do colaborador', icon: 'user-plus' },
                { id: 'user-search-by-email', label: 'Email', icon: 'settings' }
            ],
            actionLevel: 3,
            parentActionId: 'cua-add-individual',
            selectionGroupKey: 'user-search-mode'
        }));
        asiUpdateComposerState();
    }

    async function asiExecuteUserTargetAction(actionId, username) {
        const u = String(username || '').toUpperCase().trim();
        if (!u) return;

        if (actionId === 'user-individual-password') {
            await asiStartUserPasswordChange(u);
            return;
        }

        if (actionId === 'user-individual-unlock') {
            await asiStartUserUnlock(u);
            return;
        }

        if (actionId === 'user-individual-personal-data' || actionId === 'user-analyze-personal') {
            await asiStartUserData(u, 'personal');
            return;
        }

        if (actionId === 'user-individual-functions' || actionId === 'user-analyze-roles') {
            await asiStartPfcgUserRoles(u);
            return;
        }

        if (actionId === 'user-individual-profile' || actionId === 'projeto-perfil-utilizador') {
            await asiStartProjetoPerfilJob('utilizador', `Auditoria de Utilizador: ${u}`, { username: u });
            return;
        }

        // Fallback default: alterar senha
        await asiStartUserPasswordChange(u);
    }

    function asiBuildPfcgRoleSearchResultHtml(result, options = {}) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const p = escapeHtml(result.pattern || '');
        const sys = escapeHtml(result.system || asiPfcgSystem);
        const roles = Array.isArray(result.roles) ? result.roles : [];
        const count = Number(result.count != null ? result.count : roles.length);
        const heading = count > 0
            ? `✓ ${count} função(ões) com "${p}" em ${sys}.`
            : `Nenhuma função com "${p}" em ${sys}.`;
        // "selectable": usado apenas no contexto Eliminar Perfil > Pesquisar por Texto,
        // para permitir marcar as funções a eliminar em massa (checkbox por linha).
        const selectable = Boolean(options.selectable) && roles.length > 0;
        const selectId = selectable ? `asi-pfcg-bulk-select-${escapeHtml(String(options.messageId || ''))}` : '';
        const body = roles.length
            ? roles.map((r) => `
                <tr>
                    ${selectable ? `<td><input type="checkbox" class="asi-pfcg-bulk-role-checkbox" value="${escapeHtml(r.role || '')}"></td>` : ''}
                    <td style="font-family:monospace;">${escapeHtml(r.role || '')}</td>
                    <td>${escapeHtml(r.description || '-')}</td>
                </tr>
            `).join('')
            : `<tr><td colspan="${selectable ? 3 : 2}" class="asi-pfcg-list-empty">Sem resultados.</td></tr>`;
        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${count > 0 ? '#16a34a' : '#b45309'};">${heading}</div>
                    ${selectable ? `
                        <label class="asi-pfcg-bulk-select-all">
                            <input type="checkbox" onchange="asiTogglePfcgBulkSelectAll('${selectId}', this.checked)">
                            Marcar tudo / Desmarcar tudo
                        </label>
                    ` : ''}
                </div>
                <div class="asi-pfcg-result-shell"${selectable ? ` id="${selectId}"` : ''}>
                    <div class="asi-pfcg-list-wrap">
                        <div class="asi-pfcg-list-scroll">
                            <table class="asi-pfcg-list-table">
                                <thead><tr>${selectable ? '<th></th>' : ''}<th>Função</th><th>Descrição</th></tr></thead>
                                <tbody>${body}</tbody>
                            </table>
                        </div>
                        <div class="asi-pfcg-list-footer">Total: ${count}</div>
                    </div>
                    ${asiBuildPfcgRoleWarningNoteHtml(result)}
                </div>
            </div>
        `;
    }

    // Marca/desmarca todos os checkboxes de funções do card de pesquisa (contexto
    // Eliminar Perfil > Pesquisar por Texto), a partir do checkbox "Marcar tudo".
    function asiTogglePfcgBulkSelectAll(selectId, checked) {
        const container = document.getElementById(selectId);
        if (!container) return;
        container.querySelectorAll('input.asi-pfcg-bulk-role-checkbox').forEach((el) => {
            el.checked = checked;
        });
    }

    async function asiPollPfcgRoleSearch(jobId, pattern, messageId) {
        const startedAt = Date.now();
        asiStopPfcgPolling();
        asiPfcgPollingTimer = setInterval(async () => {
            if (asiPfcgPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'A pesquisa de funções PFCG está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A pesquisa de funções PFCG está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                return;
            }
            asiPfcgPollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/search/${encodeURIComponent(jobId)}`, {
                    method: 'GET', headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));
                if (!response.ok) throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                if (data.state === 'pending' || data.state === 'running') return;

                asiStopPfcgPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a pesquisa de funções PFCG.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a pesquisa de funções PFCG.', data.message || ''),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }
                const result = data && typeof data.result === 'object' ? data.result : null;
                if (!result || result.ok !== true) {
                    const detail = result && typeof result.message === 'string' ? result.message : '';
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a pesquisa de funções PFCG.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a pesquisa de funções PFCG.', detail),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    return;
                }
                // Contexto "Eliminar Perfil > Pesquisar por Texto": mostra checkbox por
                // função e troca o menu seguinte por "Eliminar Funções" / "Menu Inicial".
                const isDeleteSearchContext = asiConversationState.actionId === 'pfcg-delete-search-text';
                const resultHtml = isDeleteSearchContext
                    ? asiBuildPfcgRoleSearchResultHtml(result, { selectable: true, messageId })
                    : asiBuildPfcgRoleSearchResultHtml(result);
                const postMenu = isDeleteSearchContext
                    ? {
                        actions: [ASI_PFCG_DELETE_BULK_START_ACTION, ASI_MAIN_MENU_ACTION],
                        actionLevel: 0,
                        parentActionId: '',
                        selectionGroupKey: '__pfcg_delete_bulk_start__'
                    }
                    : asiPostResultMenu();
                if (isDeleteSearchContext) {
                    asiConversationState = { ...asiConversationState, pfcgDeleteBulkResultMessageId: messageId };
                }
                asiUpdateMessage(messageId, {
                    text: `Resultados da pesquisa "${pattern}".`,
                    html: resultHtml,
                    isProcessing: false,
                    wide: true,
                    ...postMenu
                });
                asiResetPfcgInteraction();
            } catch (error) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'Não foi possível concluir a pesquisa de funções PFCG.',
                    html: asiBuildPfcgErrorHtml('Não foi possível concluir a pesquisa de funções PFCG.'),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
            } finally {
                asiPfcgPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiStartPfcgRoleSearch(pattern) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const processingText = `A pesquisar funções com "${pattern}" em SAP ${asiPfcgSystem}...`;
        const processingMessage = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();
        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/search', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ pattern, system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) throw new Error('Resposta do backend sem job_id.');
            await asiPollPfcgRoleSearch(jobId, pattern, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: 'Não foi possível iniciar a pesquisa de funções PFCG.',
                html: asiBuildPfcgErrorHtml('Não foi possível iniciar a pesquisa de funções PFCG.', error.message || ''),
                isProcessing: false
            });
            asiResetPfcgInteraction();
            if (input) input.focus();
        }
    }

    // ── CUA: Adicionar Utilizador Função (Excel ou individual) via job sap_cockpit ──
    async function asiPollCuaJob(jobId, messageId, titulo) {
        const startedAt = Date.now();
        const timeoutMs = 300000; // GUI scripting pode ser lento
        asiStopPfcgPolling();
        asiPfcgPollingTimer = setInterval(async () => {
            if (asiPfcgPollingInFlight) return;
            if ((Date.now() - startedAt) >= timeoutMs) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: `${titulo} está a demorar mais do que o esperado.`,
                    html: asiBuildPfcgErrorHtml(`${titulo} está a demorar mais do que o esperado.`, 'Verifique o worker Windows e a sessão SAP GUI aberta.'),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                return;
            }
            asiPfcgPollingInFlight = true;
            try {
                const r = await fetch(`/api/jobs/${encodeURIComponent(jobId)}`, { headers: { 'Accept': 'application/json' } });
                const job = await r.json().catch(() => ({}));
                if (!r.ok) throw new Error((job && job.detail) || `Erro HTTP ${r.status}`);
                const state = String(job.state || '').toLowerCase();
                if (state === 'pending' || state === 'running') return;
                asiStopPfcgPolling();
                const detalhe = String(job.status || job.log || '').trim();
                if (state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: `${titulo}: falhou.`,
                        html: asiBuildPfcgErrorHtml(`${titulo}: falhou.`, detalhe),
                        isProcessing: false
                    });
                } else {
                    asiUpdateMessage(messageId, {
                        text: `${titulo}: ${detalhe || 'concluído.'}`,
                        html: `${escapeHtml(titulo)}<br><span style="color:var(--text-secondary);">${escapeHtml(detalhe || 'concluído.').replace(/\n/g, '<br>')}</span>`,
                        isProcessing: false,
                        wide: true,
                        ...asiPostResultMenu()
                    });
                }
                asiResetPfcgInteraction();
            } catch (e) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: `${titulo}: erro.`,
                    html: asiBuildPfcgErrorHtml(`${titulo}: erro.`, e.message || ''),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
            } finally {
                asiPfcgPollingInFlight = false;
            }
        }, 2000);
    }

    async function asiCuaAdicionarCriarJob(body, titulo, processingMessage) {
        const resp = await fetch('/api/salsa-it-agent/cua/adicionar', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
            body: JSON.stringify(body)
        });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) throw new Error((data && data.detail) || `Erro HTTP ${resp.status}`);
        const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
        if (!jobId) throw new Error('Resposta do backend sem job_id.');
        await asiPollCuaJob(jobId, processingMessage.id, titulo);
    }

    async function asiStartCuaAdicionarExcel() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const titulo = `Adicionar Utilizador Função (Excel, ${asiPfcgSystem})`;
        const pm = asiCreateMessage('assistant', 'A abrir o seletor de ficheiros Excel...', {
            html: asiBuildPfcgGenericProcessingHtml('A abrir o seletor de ficheiros Excel...'),
            isProcessing: true
        });
        asiAppendMessage(pm);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();
        try {
            const sel = await fetch('/api/salsa-it-agent/pfcg/create/select-excel', {
                method: 'POST', headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' }, body: '{}'
            });
            const selData = await sel.json().catch(() => ({}));
            if (!sel.ok) throw new Error((selData && selData.detail) || `Erro HTTP ${sel.status}`);
            const selJob = String(selData.job_id || '').trim();
            if (!selJob) throw new Error('Sem job de seleção de Excel.');

            asiUpdateMessage(pm.id, { text: 'Escolha o ficheiro Excel na janela do worker...', html: asiBuildPfcgGenericProcessingHtml('Escolha o ficheiro Excel na janela do worker...'), isProcessing: true });

            const started = Date.now();
            let selectionId = '';
            while (Date.now() - started < 120000) {
                await new Promise(r => setTimeout(r, 1500));
                const p = await fetch(`/api/salsa-it-agent/pfcg/create/select-excel/${encodeURIComponent(selJob)}`, { headers: { 'Accept': 'application/json' } });
                const pd = await p.json().catch(() => ({}));
                if (!p.ok) throw new Error((pd && pd.detail) || `Erro HTTP ${p.status}`);
                if (pd.state === 'pending' || pd.state === 'running') continue;
                if (pd.state === 'failed') throw new Error(pd.message || 'Seleção de Excel falhou.');
                selectionId = String(pd.selection_id || '').trim();
                if (pd.file_name) asiAppendMessage(asiCreateMessage('user', `Ficheiro: ${pd.file_name}`));
                break;
            }
            if (!selectionId) throw new Error('Seleção de Excel expirou.');

            asiUpdateMessage(pm.id, { text: `${titulo} em curso...`, html: asiBuildPfcgGenericProcessingHtml(`${titulo} em curso...`), isProcessing: true });
            await asiCuaAdicionarCriarJob({ mode: 'excel', selection_id: selectionId, system: asiPfcgSystem }, titulo, { id: pm.id });
        } catch (e) {
            asiUpdateMessage(pm.id, { text: `${titulo}: não iniciado.`, html: asiBuildPfcgErrorHtml(`${titulo}: não iniciado.`, e.message || ''), isProcessing: false });
            asiResetPfcgInteraction();
            if (input) input.focus();
        }
    }

    async function asiStartCuaAdicionarIndividual(username, agrName, subsystem) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const titulo = `Adicionar ${agrName} a ${username} (${asiPfcgSystem})`;
        const pm = asiCreateMessage('assistant', `${titulo} em curso...`, {
            html: asiBuildPfcgGenericProcessingHtml(`${titulo} em curso...`),
            isProcessing: true
        });
        asiAppendMessage(pm);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true, cuaAdd: {} };
        asiUpdateComposerState();
        try {
            await asiCuaAdicionarCriarJob({ mode: 'individual', username, agr_name: agrName, subsystem, system: asiPfcgSystem }, titulo, { id: pm.id });
        } catch (e) {
            asiUpdateMessage(pm.id, { text: `${titulo}: não iniciado.`, html: asiBuildPfcgErrorHtml(`${titulo}: não iniciado.`, e.message || ''), isProcessing: false });
            asiResetPfcgInteraction();
            if (input) input.focus();
        }
    }

    // Remover Utilizador Função: pede utilizador -> lista as funções dele -> escolhe -> subsistema -> remove
    // Quando não é possível listar as funções do utilizador (ex.: RFC do CUA
    // indisponível), oferece a entrada manual do AGR_NAME e segue o mesmo fluxo.
    function asiCuaRemovePedirFuncaoManual(username, messageId, motivo) {
        asiStopPfcgPolling();
        const detalhe = motivo ? ` (${motivo})` : '';
        if (messageId) {
            asiUpdateMessage(messageId, {
                text: `Não consegui listar as funções de ${username}${detalhe}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não consegui listar as funções de ${username}${detalhe}.`,
                    'Indique manualmente a função (AGR_NAME) a remover.'
                ),
                isProcessing: false
            });
        }
        asiAppendMessage(asiCreateMessage('assistant', `Qual é a função (AGR_NAME) a remover de ${username}?`));
        asiResetPfcgInteraction({ awaitingInput: ASI_CUA_RM_ROLE_INPUT });
        asiConversationState = { ...asiConversationState, cuaRm: { username } };
        asiUpdateComposerState();
        const { input } = asiGetElements();
        if (input) input.focus();
    }

    async function asiStartCuaRemoveList(username) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const processingText = `A procurar as funções de ${username} em SAP ${asiPfcgSystem}...`;
        const pm = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(pm);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();
        try {
            const resp = await fetch('/api/salsa-it-agent/pfcg/user/roles', {
                method: 'POST', headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ username, system: asiPfcgSystem })
            });
            const data = await resp.json().catch(() => ({}));
            if (!resp.ok) throw new Error((data && data.detail) || `Erro HTTP ${resp.status}`);
            const jobId = String(data.job_id || '').trim();
            if (!jobId) throw new Error('Sem job_id.');

            const startedAt = Date.now();
            asiStopPfcgPolling();
            asiPfcgPollingTimer = setInterval(async () => {
                if (asiPfcgPollingInFlight) return;
                if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                    asiCuaRemovePedirFuncaoManual(username, pm.id, 'a procura demorou demasiado');
                    return;
                }
                asiPfcgPollingInFlight = true;
                try {
                    const p = await fetch(`/api/salsa-it-agent/pfcg/user/roles/${encodeURIComponent(jobId)}`, { headers: { 'Accept': 'application/json' } });
                    const pd = await p.json().catch(() => ({}));
                    if (!p.ok) throw new Error((pd && pd.detail) || `Erro HTTP ${p.status}`);
                    if (pd.state === 'pending' || pd.state === 'running') return;
                    asiStopPfcgPolling();
                    if (pd.state === 'failed' || !pd.result || pd.result.ok !== true) {
                        const motivo = (pd.result && pd.result.message) || pd.message || 'RFC indisponível';
                        asiCuaRemovePedirFuncaoManual(username, pm.id, motivo);
                        return;
                    }
                    const roles = Array.isArray(pd.result.roles) ? pd.result.roles : [];
                    if (!roles.length) {
                        asiUpdateMessage(pm.id, {
                            text: `${username} não tem funções atribuídas em ${asiPfcgSystem}.`,
                            html: asiBuildPfcgUserRolesResultHtml(pd.result),
                            isProcessing: false, wide: true, ...asiPostResultMenu()
                        });
                        asiResetPfcgInteraction();
                        return;
                    }
                    const actions = roles.slice(0, 30).map((r) => ({
                        id: `cuarm|${username}|${r.role}`,
                        label: r.role + (r.description ? ` — ${r.description}` : ''),
                        icon: 'trash'
                    }));
                    asiUpdateMessage(pm.id, {
                        text: `Funções de ${username}. Escolha a que deseja remover:`,
                        html: asiBuildPfcgUserRolesResultHtml(pd.result),
                        isProcessing: false, wide: true,
                        actions, actionLevel: 3, parentActionId: 'cua-remove', selectionGroupKey: '__cua_rm__'
                    });
                    asiResetPfcgInteraction();
                } catch (e) {
                    asiCuaRemovePedirFuncaoManual(username, pm.id, e.message || 'erro ao consultar');
                } finally {
                    asiPfcgPollingInFlight = false;
                }
            }, ASI_PFCG_POLL_INTERVAL_MS);
        } catch (e) {
            asiCuaRemovePedirFuncaoManual(username, pm.id, e.message || 'não foi possível iniciar');
        }
    }

    async function asiStartCuaRemoverIndividual(username, agrName, subsystem) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const titulo = `Remover ${agrName} de ${username} (${asiPfcgSystem})`;
        const pm = asiCreateMessage('assistant', `${titulo} em curso...`, {
            html: asiBuildPfcgGenericProcessingHtml(`${titulo} em curso...`),
            isProcessing: true
        });
        asiAppendMessage(pm);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true, cuaRm: {} };
        asiUpdateComposerState();
        try {
            const resp = await fetch('/api/salsa-it-agent/cua/remover', {
                method: 'POST', headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ mode: 'individual', username, agr_name: agrName, subsystem, system: asiPfcgSystem })
            });
            const data = await resp.json().catch(() => ({}));
            if (!resp.ok) throw new Error((data && data.detail) || `Erro HTTP ${resp.status}`);
            const jobId = String(data.job_id || '').trim();
            if (!jobId) throw new Error('Sem job_id.');
            await asiPollCuaJob(jobId, pm.id, titulo);
        } catch (e) {
            asiUpdateMessage(pm.id, { text: `${titulo}: não iniciado.`, html: asiBuildPfcgErrorHtml(`${titulo}: não iniciado.`, e.message || ''), isProcessing: false });
            asiResetPfcgInteraction();
            if (input) input.focus();
        }
    }

    function asiStopObycPolling() {
        if (asiObycPollingTimer) {
            clearInterval(asiObycPollingTimer);
            asiObycPollingTimer = null;
        }
        asiObycPollingInFlight = false;
    }

    function asiBuildObycResultHtml(system, statusText = '', entryMode = '') {
        asiEnsurePfcgResultStyles();
        const safeSystem = escapeHtml(String(system || '').trim().toUpperCase() || 'SAP');
        const cleanedStatus = String(statusText || '').trim();
        const safeStatus = cleanedStatus
            ? escapeHtml(cleanedStatus).replace(/\n/g, '<br>')
            : '<span style="color:var(--text-secondary);">Sem mensagem adicional devolvida pelo SAP.</span>';
        const entryModeLabel = entryMode === 'criar' ? 'Criar Entradas' : entryMode === 'alterar' ? 'Alterar Entradas' : '';
        // Campo "Estado" montado à mão (em vez de asiBuildPfcgResultField) porque
        // safeStatus já vem escapado com <br> a marcar quebras de linha — passar por
        // outro escapeHtml transformava-os de volta em "&lt;br&gt;" literal.
        const summaryFields = [
            asiBuildPfcgResultField('Transação', 'OBYC', 'asi-pfcg-result-value--nowrap'),
            entryModeLabel ? asiBuildPfcgResultField('Modo', entryModeLabel) : '',
            `
            <div class="asi-pfcg-result-field asi-pfcg-result-field--span2">
                <span class="asi-pfcg-result-label">Estado</span>
                <span class="asi-pfcg-result-value">${safeStatus}</span>
            </div>
            `
        ].join('');

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#16a34a;">✓ OBYC aberta em ${safeSystem}</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${summaryFields}
                    </div>
                </div>
            </div>
        `;
    }

    // Ordem de campos T030 tal como usada na validação Excel (ver
    // OBYC_VALIDATION_REQUEST_FIELDS em sap_rfc/obyc_service.py). Permite
    // interpretar colas posicionais (ex.: copiadas de Excel/SAP, separadas
    // por tabs) sem exigir o formato CAMPO=VALOR.
    const ASI_OBYC_T030_POSITIONAL_FIELDS = ['KTOPL', 'KTOSL', 'BWMOD', 'KOMOK', 'BKLAS', 'KONTS', 'KONTH'];

    function asiParseObycFilters(rawText, table) {
        const text = String(rawText || '').trim();
        if (!text) return [];

        // Cola posicional: só para T030, só quando não há nenhum "=" no texto
        // (senão seria ambíguo com o formato CAMPO=VALOR) e só quando o
        // número de valores bate certo com um prefixo conhecido dos campos
        // T030 (5 ou 7 valores).
        const safeTable = String(table || '').trim().toUpperCase();
        if (safeTable === 'T030' && !text.includes('=')) {
            const tokens = text.split(/\s+/).map((t) => t.trim()).filter(Boolean);
            if (tokens.length === 5 || tokens.length === 7) {
                return tokens.map((value, i) => ({ field: ASI_OBYC_T030_POSITIONAL_FIELDS[i], value }));
            }
        }

        return text
            .split(/[;\n,]+/)
            .map((chunk) => chunk.trim())
            .filter(Boolean)
            .map((chunk) => {
                const idx = chunk.indexOf('=');
                if (idx < 0) return null;
                const field = chunk.slice(0, idx).trim().toUpperCase();
                const value = chunk.slice(idx + 1).trim();
                if (!field || !value) return null;
                return { field, value };
            })
            .filter(Boolean);
    }

    function asiPresentObycFiltersPrompt(table) {
        const safeTable = String(table || 'T030').trim().toUpperCase() || 'T030';
        const positionalHint = safeTable === 'T030'
            ? ` Também pode colar os ${ASI_OBYC_T030_POSITIONAL_FIELDS.length} valores por ordem (${ASI_OBYC_T030_POSITIONAL_FIELDS.join('/')}), separados por espaço/tab, como copiado do Excel/SAP.`
            : '';
        asiAppendMessage(asiCreateMessage(
            'assistant',
            `Que chave(s) deseja analisar em ${safeTable}? Indique no formato CAMPO=VALOR; CAMPO2=VALOR2 (ex.: KTOPL=YCOA; KTOSL=BSX).${positionalHint}`
        ));
        asiConversationState = { ...asiConversationState, awaitingInput: ASI_OBYC_ANALYSIS_FILTERS_INPUT, isBusy: false };
        asiUpdateComposerState();
        const { input } = asiGetElements();
        if (input) input.focus();
    }

    function asiFindQuickActionTrail(actionId, actions = salsaAgentActions, trail = []) {
        for (const action of actions) {
            if (!action) continue;
            const nextTrail = trail.concat(action);
            if (action.id === actionId) {
                return nextTrail;
            }
            if (Array.isArray(action.children) && action.children.length > 0) {
                const found = asiFindQuickActionTrail(actionId, action.children, nextTrail);
                if (found) {
                    return found;
                }
            }
        }
        return null;
    }

    function asiBuildQuickActionTrail(actionId, fallbackParts = []) {
        const path = asiFindQuickActionTrail(actionId);
        const labels = Array.isArray(path)
            ? path.map((action) => String(action && (action.label || action.id) || '').trim()).filter(Boolean)
            : [];
        if (labels.length === 0) {
            return fallbackParts.filter(Boolean).join(' > ');
        }
        return labels.join(' > ');
    }

    function asiBuildQuickActionBreadcrumb(actionId, extraLabels = []) {
        const path = asiFindQuickActionTrail(actionId);
        const labels = [];
        if (Array.isArray(path)) {
            for (const action of path) {
                const label = String(action && (action.label || action.id) || '').trim();
                if (label) labels.push(label);
            }
        }
        for (const label of extraLabels) {
            const text = String(label || '').trim();
            if (text) labels.push(text);
        }
        if (labels.length === 0) {
            return extraLabels
                .map((label) => String(label || '').trim())
                .filter(Boolean);
        }
        return labels;
    }

    function asiBuildObycAnalysisHtml(payload, system) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const safeSystem = escapeHtml(String(system || payload.system || 'SAP').trim().toUpperCase() || 'SAP');
        const safeTable = String(payload.table || 'T030').trim().toUpperCase() || 'T030';
        const filters = Array.isArray(payload.filters) ? payload.filters : [];
        const rows = Array.isArray(payload.rows) ? payload.rows : [];
        const columns = Array.isArray(payload.fields) && payload.fields.length > 0
            ? payload.fields
            : (rows[0] ? Object.keys(rows[0]) : []);
        const message = String(payload.message || `Consulta read-only concluída na tabela ${safeTable}.`);
        const filtersLabel = filters.length > 0
            ? filters.map((f) => `${f.field}=${f.value}`).join('; ')
            : 'Sem chaves';
        const headerCells = columns.map((col) => `<th>${escapeHtml(String(col || ''))}</th>`).join('');
        const bodyRows = rows.length > 0
            ? rows.map((row) => {
                const cells = columns.map((col) => `<td>${escapeHtml(String((row && row[col]) || ''))}</td>`).join('');
                return `<tr>${cells}</tr>`;
            }).join('')
            : `<tr><td colspan="${Math.max(columns.length, 1)}" class="asi-pfcg-list-empty">Sem registos encontrados.</td></tr>`;

        const summaryFields = [
            asiBuildPfcgResultField('Tabela', safeTable, 'asi-pfcg-result-value--nowrap'),
            asiBuildPfcgResultField('Registos', rows.length, 'asi-pfcg-result-value--nowrap'),
            asiBuildPfcgResultField('Chaves', filtersLabel, '', true),
            asiBuildPfcgResultField('Mensagem', message, '', true),
        ].join('');

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#16a34a;">✓ OBYC consultada em ${safeSystem}</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${summaryFields}
                    </div>
                    <div class="asi-pfcg-result-shell" style="overflow:auto;">
                        <table class="asi-pfcg-list-table">
                            <thead><tr>${headerCells}</tr></thead>
                            <tbody>${bodyRows}</tbody>
                        </table>
                    </div>
                </div>
            </div>
        `;
    }

    function asiBuildObycExcelPreviewHtml(result) {
        const fileName = String(result && result.file_name ? result.file_name : 'Excel').trim();
        const sheetName = String(result && result.sheet_name ? result.sheet_name : '').trim();
        const headers = Array.isArray(result && result.headers) ? result.headers : [];
        const validationHeaders = Array.isArray(result && result.validation_headers) ? result.validation_headers : [];
        const rows = Array.isArray(result && result.rows) ? result.rows : [];
        const rowCount = Number(result && result.row_count ? result.row_count : rows.length || 0);
        const previewCount = Number(result && result.preview_count ? result.preview_count : rows.length || 0);
        const dataColumns = validationHeaders.length > 0 ? validationHeaders : (headers.length > 0 ? headers : (rows[0] ? Object.keys(rows[0]) : []));
        const displayColumns = headers.length === dataColumns.length && headers.length > 0 ? headers : dataColumns;
        const columnPairs = dataColumns.map((column, index) => {
            const key = String(column || '').trim();
            const label = String(displayColumns[index] || column || '').trim();
            return { key, label };
        }).filter((column) => column.key || column.label);
        const headerHtml = columnPairs.map((column) => `<th>${escapeHtml(column.label || column.key)}</th>`).join('');
        const bodyHtml = rows.length > 0
            ? rows.map((row) => {
                const cells = columnPairs.map((column) => {
                    const value = row && Object.prototype.hasOwnProperty.call(row, column.key)
                        ? row[column.key]
                        : (row && Object.prototype.hasOwnProperty.call(row, column.label) ? row[column.label] : '');
                    return `<td>${escapeHtml(String(value || ''))}</td>`;
                }).join('');
                return `<tr>${cells}</tr>`;
            }).join('')
            : `<tr><td colspan="${Math.max(columnPairs.length, 1)}" class="asi-pfcg-list-empty">Sem linhas lidas.</td></tr>`;

        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const summaryFields = [
            asiBuildPfcgResultField('Ficheiro', fileName, 'asi-pfcg-result-value--nowrap'),
            asiBuildPfcgResultField('Folha', sheetName || 'Folha principal'),
            asiBuildPfcgResultField('Linhas lidas', rowCount),
            asiBuildPfcgResultField('Pré-visualização', `${previewCount} linhas`)
        ].join('');

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#0f766e;">✓ Excel lido em modo leitura</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${summaryFields}
                    </div>
                    <div class="asi-pfcg-result-shell" style="overflow:auto;">
                        <table class="asi-pfcg-list-table">
                            <thead><tr>${headerHtml}</tr></thead>
                            <tbody>${bodyHtml}</tbody>
                        </table>
                    </div>
                </div>
            </div>
        `;
    }

    function asiPresentObycTableSelection() {
        asiAppendMessage(asiCreateMessage('assistant', 'Que tabela deseja consultar em OBYC?', {
            breadcrumb: asiBuildQuickActionBreadcrumb('obyc-analisar', [asiPfcgSystem]),
            actions: [
                { id: 'obyc-table-t030', label: 'T030', icon: 'database', level: 0, parentActionId: 'obyc-analisar', selectionGroupKey: 'obyc-table' },
                { id: 'obyc-table-t030k', label: 'T030K', icon: 'database', level: 0, parentActionId: 'obyc-analisar', selectionGroupKey: 'obyc-table' },
                { id: 'obyc-table-t030r', label: 'T030R', icon: 'database', level: 0, parentActionId: 'obyc-analisar', selectionGroupKey: 'obyc-table' },
                { id: 'obyc-table-other', label: 'Outra tabela', icon: 'database', level: 0, parentActionId: 'obyc-analisar', selectionGroupKey: 'obyc-table' },
                ASI_MAIN_MENU_ACTION,
            ],
            selectionGroupKey: 'obyc-table',
        }));
    }

    function asiPresentObycAnalysisModeMenu() {
        asiAppendMessage(asiCreateMessage('assistant', 'Como pretende pesquisar a OBYC?', {
            breadcrumb: asiBuildQuickActionBreadcrumb('obyc-analisar', [asiPfcgSystem]),
            actions: [
                { id: 'obyc-analisar-excel', label: 'Ficheiro Excel', icon: 'upload', level: 0, parentActionId: 'obyc-analisar', selectionGroupKey: 'obyc-analysis-mode' },
                { id: 'obyc-analisar-individual', label: 'Individual', icon: 'analysis', level: 0, parentActionId: 'obyc-analisar', selectionGroupKey: 'obyc-analysis-mode' },
                ASI_MAIN_MENU_ACTION,
            ],
            selectionGroupKey: 'obyc-analysis-mode',
        }));
    }

    async function asiPollObycJob(jobId, system, messageId, entryMode = '') {
        const startedAt = Date.now();
        asiStopObycPolling();
        asiObycPollingTimer = setInterval(async () => {
            if (asiObycPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopObycPolling();
                asiUpdateMessage(messageId, {
                    text: `A abertura da OBYC está a demorar mais do que o esperado em ${system}.`,
                    html: asiBuildPfcgErrorHtml(
                        `A abertura da OBYC está a demorar mais do que o esperado em ${system}.`,
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                return;
            }

            asiObycPollingInFlight = true;
            try {
                const response = await fetch(`/api/jobs/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const job = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((job && job.detail) || `Erro HTTP ${response.status}`);
                }

                if (job.state === 'pending' || job.state === 'running') {
                    return;
                }

                asiStopObycPolling();

                if (job.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível abrir a OBYC em ${system}.`,
                        html: asiBuildPfcgErrorHtml(
                            `Não foi possível abrir a OBYC em ${system}.`,
                            String(job.status || job.error || 'Verifique o log do worker SAP.').trim()
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                asiUpdateMessage(messageId, {
                    text: `OBYC aberta em ${system}.`,
                    html: asiBuildObycResultHtml(system, String(job.status || '').trim(), entryMode),
                    isProcessing: false,
                    wide: true,
                    actions: [ASI_MAIN_MENU_ACTION],
                    actionLevel: 0,
                    parentActionId: '',
                    selectionGroupKey: '__obyc_result__'
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } catch (error) {
                asiStopObycPolling();
                asiUpdateMessage(messageId, {
                    text: `Não foi possível concluir a abertura da OBYC em ${system}.`,
                    html: asiBuildPfcgErrorHtml(
                        `Não foi possível concluir a abertura da OBYC em ${system}.`,
                        error.message || ''
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } finally {
                asiObycPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiStartObycOpenTransaction(mode = 'configurar', entryMode = '') {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const system = String(asiPfcgSystem || 'PRD').trim().toUpperCase() || 'PRD';

        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        const processingText = mode === 'analisar'
            ? `A analisar OBYC em SAP ${system}...`
            : entryMode === 'criar'
                ? `A abrir criação de entradas na OBYC em SAP ${system}...`
                : entryMode === 'alterar'
                    ? `A abrir alteração de entradas na OBYC em SAP ${system}...`
                    : `A configurar OBYC em SAP ${system}...`;
        const processingMessage = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/configuracoes/obyc', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({ system })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }

            const jobId = String(data.job_id || '').trim();
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            await asiPollObycJob(jobId, system, processingMessage.id, entryMode);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível abrir a OBYC em ${system}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível abrir a OBYC em ${system}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
        }
    }

    async function asiPollObycAnalysisJob(jobId, system, messageId) {
        const startedAt = Date.now();
        asiStopObycPolling();
        asiObycPollingTimer = setInterval(async () => {
            if (asiObycPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopObycPolling();
                asiUpdateMessage(messageId, {
                    text: `A consulta da OBYC demorou mais do que o esperado em ${system}.`,
                    html: asiBuildPfcgErrorHtml(
                        `A consulta da OBYC demorou mais do que o esperado em ${system}.`,
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                return;
            }

            asiObycPollingInFlight = true;
            try {
                const response = await fetch(`/api/jobs/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const job = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((job && job.detail) || `Erro HTTP ${response.status}`);
                }

                if (job.state === 'pending' || job.state === 'running') {
                    return;
                }

                asiStopObycPolling();

                if (job.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível consultar a OBYC em ${system}.`,
                        html: asiBuildPfcgErrorHtml(
                            `Não foi possível consultar a OBYC em ${system}.`,
                            String(job.status || job.error || 'Verifique o log do worker SAP.').trim()
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                const rawStatus = String(job.status || '').trim();
                let payload = null;
                if (rawStatus) {
                    try {
                        payload = JSON.parse(rawStatus);
                    } catch {
                        payload = null;
                    }
                }

                const safePayload = payload && typeof payload === 'object'
                    ? payload
                    : {
                        system,
                        table: asiObycAnalysisTable,
                        filters: [],
                        rows: [],
                        fields: [],
                        message: rawStatus || 'Consulta read-only concluída.',
                    };

                asiUpdateMessage(messageId, {
                    text: safePayload.message || `OBYC consultada em ${system}.`,
                    html: asiBuildObycAnalysisHtml(safePayload, system),
                    isProcessing: false,
                    wide: true,
                    actions: [ASI_MAIN_MENU_ACTION],
                    actionLevel: 0,
                    parentActionId: '',
                    selectionGroupKey: '__obyc_result__'
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } catch (error) {
                asiStopObycPolling();
                asiUpdateMessage(messageId, {
                    text: `Não foi possível concluir a consulta da OBYC em ${system}.`,
                    html: asiBuildPfcgErrorHtml(
                        `Não foi possível concluir a consulta da OBYC em ${system}.`,
                        error.message || ''
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } finally {
                asiObycPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiStartObycAnalysis(table, filters) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const system = String(asiPfcgSystem || 'PRD').trim().toUpperCase() || 'PRD';
        const normalizedTable = String(table || 'T030').trim().toUpperCase() || 'T030';
        const normalizedFilters = Array.isArray(filters) ? filters : [];

        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        const filterLabel = normalizedFilters.length > 0
            ? normalizedFilters.map((item) => `${item.field}=${item.value}`).join('; ')
            : '';
        const processingText = filterLabel
            ? `A consultar ${normalizedTable} em SAP ${system} via RFC...`
            : `A consultar ${normalizedTable} em SAP ${system} via RFC...`;
        const processingMessage = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/configuracoes/obyc/analisar', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({ system, table: normalizedTable, filters: normalizedFilters })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }

            const jobId = String(data.job_id || '').trim();
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            await asiPollObycAnalysisJob(jobId, system, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível consultar a OBYC em ${system}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível consultar a OBYC em ${system}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
        }
    }

    async function asiStartPfcgCreateExcelSelection() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const roleName = String(asiConversationState.lastPfcgRoleName || asiConversationState.pendingRoleName || '').trim();

        const processingMessage = asiCreateMessage('assistant', 'A abrir o seletor de ficheiros Excel...', {
            html: asiBuildPfcgExcelProcessingHtml('', 'A abrir o seletor de ficheiros Excel...'),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = {
            ...asiConversationState,
            pendingRoleName: roleName,
            lastPfcgRoleName: roleName,
            pendingExcelMessageId: processingMessage.id,
            pendingExcelSelectionJobId: '',
            pendingExcelAnalyzeJobId: '',
            pendingExcelFileName: '',
            isBusy: true
        };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/create/select-excel', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({})
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }

            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            asiConversationState = {
                ...asiConversationState,
                pendingExcelSelectionJobId: jobId,
                pendingExcelMessageId: processingMessage.id,
                isBusy: true
            };
            asiUpdateComposerState();
            await asiStartPfcgCreateExcelSelectionPolling(jobId, roleName, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: 'Não foi possível iniciar a preparação do Excel.',
                html: asiBuildPfcgErrorHtml(
                    'Não foi possível iniciar a preparação do Excel.',
                    error.message || ''
                ),
                isProcessing: false
            });
            asiResetPfcgInteraction();
            asiConversationState = {
                ...asiConversationState,
                lastPfcgRoleName: roleName
            };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    async function asiStartPfcgCreateExcelSelectionPolling(jobId, roleName, messageId) {
        const { input } = asiGetElements();
        const startedAt = Date.now();

        asiStopPfcgPolling();
        asiPfcgPollingTimer = setInterval(async () => {
            if (asiPfcgPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'A seleção do ficheiro Excel está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A seleção do ficheiro Excel está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                asiConversationState = {
                    ...asiConversationState,
                    lastPfcgRoleName: roleName
                };
                asiUpdateComposerState();
                return;
            }

            asiPfcgPollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/create/select-excel/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: {
                        'Accept': 'application/json'
                    }
                });
                const data = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }

                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível selecionar o ficheiro Excel.',
                        html: asiBuildPfcgErrorHtml(
                            'Não foi possível selecionar o ficheiro Excel.',
                            data.message || ''
                        ),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    asiConversationState = {
                        ...asiConversationState,
                        lastPfcgRoleName: roleName
                    };
                    asiUpdateComposerState();
                    return;
                }

                const fileName = String(data.file_name || '').trim();
                const selectionId = String(data.selection_id || jobId).trim();
                if (!fileName || !selectionId) {
                    throw new Error('Seleção de Excel concluída sem dados válidos.');
                }

                asiConversationState = {
                    ...asiConversationState,
                    pendingExcelSelectionJobId: selectionId,
                    pendingExcelFileName: fileName,
                    pendingExcelMessageId: messageId,
                    lastPfcgRoleName: roleName,
                    awaitingInput: '',
                    isBusy: true
                };
                asiUpdateMessage(messageId, {
                    text: `Ficheiro ${fileName} selecionado. A ler registos da sheet PFCG_CREATE...`,
                    html: asiBuildPfcgExcelProcessingHtml(fileName, `Ficheiro ${fileName} selecionado. A ler registos da sheet PFCG_CREATE...`),
                    isProcessing: true
                });
                asiUpdateComposerState();
                asiStartPfcgCreateExcelAnalysis(roleName, selectionId, fileName, messageId).catch((error) => {
                    console.error(error);
                });
            } catch (error) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'Não foi possível selecionar o ficheiro Excel.',
                    html: asiBuildPfcgErrorHtml(
                        'Não foi possível selecionar o ficheiro Excel.',
                        error.message || ''
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                asiConversationState = {
                    ...asiConversationState,
                    lastPfcgRoleName: roleName
                };
                asiUpdateComposerState();
            } finally {
                asiPfcgPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiStartPfcgCreateExcelAnalysis(roleName, selectionId, fileName, messageId) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        try {
            const fallbackRoleName = String(roleName || 'PFCG_CREATE').trim().toUpperCase() || 'PFCG_CREATE';
            const response = await fetch('/api/salsa-it-agent/pfcg/create/analyze', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({
                    role_name: fallbackRoleName,
                    selection_id: selectionId
                })
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }

            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            asiConversationState = {
                ...asiConversationState,
                pendingExcelAnalyzeJobId: jobId,
                pendingExcelFileName: fileName,
                pendingExcelMessageId: messageId,
                lastPfcgRoleName: roleName,
                isBusy: true
            };
            asiUpdateComposerState();
            await asiStartPfcgCreateExcelAnalysisPolling(jobId, roleName, fileName, messageId);
        } catch (error) {
            asiUpdateMessage(messageId, {
                text: 'Não foi possível analisar o ficheiro Excel.',
                html: asiBuildPfcgErrorHtml(
                    'Não foi possível analisar o ficheiro Excel.',
                    error.message || ''
                ),
                isProcessing: false
            });
            asiResetPfcgInteraction();
            asiConversationState = {
                ...asiConversationState,
                lastPfcgRoleName: roleName
            };
            asiUpdateComposerState();
        }
    }

    async function asiStartPfcgCreateExcelAnalysisPolling(jobId, roleName, fileName, messageId) {
        const { input } = asiGetElements();
        const startedAt = Date.now();

        asiStopPfcgPolling();
        asiPfcgPollingTimer = setInterval(async () => {
            if (asiPfcgPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'A análise do ficheiro Excel está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A análise do ficheiro Excel está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                asiConversationState = {
                    ...asiConversationState,
                    lastPfcgRoleName: roleName
                };
                asiUpdateComposerState();
                return;
            }

            asiPfcgPollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/create/analyze/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: {
                        'Accept': 'application/json'
                    }
                });
                const data = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }

                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: 'Não é possível preparar a criação.',
                        html: asiBuildPfcgErrorHtml(
                            'Não é possível preparar a criação.',
                            data.message || ''
                        ),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    asiConversationState = {
                        ...asiConversationState,
                        lastPfcgRoleName: roleName
                    };
                    asiUpdateComposerState();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : null;
                if (!result || result.ok !== true) {
                    const safeDetail = result && Array.isArray(result.errors) && result.errors.length
                        ? result.errors.join('\n')
                        : (result && typeof result.message === 'string' ? result.message : '');
                    asiUpdateMessage(messageId, {
                        text: 'Não é possível preparar a criação.',
                        html: asiBuildPfcgErrorHtml(
                            'Não é possível preparar a criação.',
                            safeDetail
                        ),
                        isProcessing: false
                    });
                    asiResetPfcgInteraction();
                    asiConversationState = {
                        ...asiConversationState,
                        lastPfcgRoleName: roleName
                    };
                    asiUpdateComposerState();
                    return;
                }

                const successText = result?.sheet === 'PFCG_CREATE'
                    ? 'Registos da sheet PFCG_CREATE carregados com sucesso.'
                    : 'O Perfil está pronto para preparação da execução.';

                if (String(result.status || '').toUpperCase() === 'VALID') {
                    asiUpdateMessage(messageId, {
                        text: successText,
                        html: asiBuildPfcgExcelResultHtml(result, fileName),
                        isProcessing: false,
                        wide: true
                    });
                } else {
                    asiUpdateMessage(messageId, {
                        text: 'Não é possível preparar a criação.',
                        html: asiBuildPfcgExcelResultHtml(result, fileName),
                        isProcessing: false,
                        wide: true
                    });
                }
                asiResetPfcgInteraction();
                asiConversationState = {
                    ...asiConversationState,
                    lastPfcgRoleName: roleName
                };
                asiUpdateComposerState();
            } catch (error) {
                asiStopPfcgPolling();
                asiUpdateMessage(messageId, {
                    text: 'Não é possível preparar a criação.',
                    html: asiBuildPfcgErrorHtml(
                        'Não é possível preparar a criação.',
                        error.message || ''
                    ),
                    isProcessing: false
                });
                asiResetPfcgInteraction();
                asiConversationState = {
                    ...asiConversationState,
                    lastPfcgRoleName: roleName
                };
                asiUpdateComposerState();
            } finally {
                asiPfcgPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    function asiStopPfcgSubPolling() {
        if (asiPfcgSubPollingTimer) {
            clearInterval(asiPfcgSubPollingTimer);
            asiPfcgSubPollingTimer = null;
        }
        asiPfcgSubPollingInFlight = false;
    }

    function asiPfcgSubAnalysisFailMessage(kind) {
        return kind === 'transactions'
            ? 'Não foi possível concluir a análise de transações da função em PRD.'
            : 'Não foi possível concluir a análise de utilizadores da função em PRD.';
    }

    async function asiPollPfcgSubAnalysis(jobId, roleName, messageId, kind) {
        const startedAt = Date.now();
        const pollUrl = kind === 'transactions'
            ? `/api/salsa-it-agent/pfcg/transactions/analyze/${encodeURIComponent(jobId)}`
            : `/api/salsa-it-agent/pfcg/users/analyze/${encodeURIComponent(jobId)}`;
        const failMessage = asiPfcgSubAnalysisFailMessage(kind);

        asiStopPfcgSubPolling();
        asiPfcgSubPollingTimer = setInterval(async () => {
            if (asiPfcgSubPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_SUB_POLL_TIMEOUT_MS) {
                asiStopPfcgSubPolling();
                asiUpdateMessage(messageId, {
                    text: 'A análise está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A análise está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                return;
            }

            asiPfcgSubPollingInFlight = true;
            try {
                const response = await fetch(pollUrl, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }

                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgSubPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: failMessage,
                        html: asiBuildPfcgErrorHtml(failMessage, data.message || ''),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : null;
                if (!result || result.ok !== true) {
                    const safeDetail = result && typeof result.message === 'string' ? result.message : '';
                    asiUpdateMessage(messageId, {
                        text: failMessage,
                        html: asiBuildPfcgErrorHtml(failMessage, safeDetail),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                if (result.status === 'NAO_EXISTE') {
                    asiUpdateMessage(messageId, {
                        text: 'A função não existe em PRD.',
                        html: asiBuildPfcgErrorHtml(
                            'A função não existe em PRD.',
                            'Não é possível consultar transações/utilizadores de uma função inexistente.'
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                const count = Number(result.count || 0);
                const html = kind === 'transactions'
                    ? asiBuildPfcgTransactionsResultHtml(result, roleName)
                    : asiBuildPfcgUsersResultHtml(result, roleName);
                const successText = kind === 'transactions'
                    ? `✓ Foram encontradas ${count} transações na função.`
                    : `✓ Foram encontrados ${count} utilizadores atribuídos à função.`;
                const footerActions = kind === 'transactions'
                    ? [ASI_PFCG_ROLE_BACK_TO_CARD_ACTION, ASI_PFCG_ROLE_ANALYZE_USERS_ACTION]
                    : [ASI_PFCG_ROLE_BACK_TO_CARD_ACTION, ASI_PFCG_ROLE_ANALYZE_TRANSACTIONS_ACTION];

                asiUpdateMessage(messageId, {
                    text: successText,
                    html,
                    isProcessing: false,
                    wide: true,
                    actions: footerActions,
                    actionLevel: 0,
                    parentActionId: '',
                    selectionGroupKey: `__pfcg_role_${kind}__`
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } catch (error) {
                asiStopPfcgSubPolling();
                asiUpdateMessage(messageId, {
                    text: failMessage,
                    html: asiBuildPfcgErrorHtml(failMessage),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } finally {
                asiPfcgSubPollingInFlight = false;
            }
        }, ASI_PFCG_SUB_POLL_INTERVAL_MS);
    }

    async function asiStartPfcgRoleSubAnalysis(kind) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const roleName = asiPfcgRoleState && asiPfcgRoleState.role
            ? String(asiPfcgRoleState.role).trim()
            : '';
        if (!roleName) {
            asiAppendMessage(asiCreateMessage(
                'assistant',
                'Não foi possível identificar a função analisada em PRD. Volte a analisar a função e tente novamente.'
            ));
            return;
        }

        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        const userText = kind === 'transactions'
            ? `Quero analisar as transações da função ${roleName}.`
            : `Quero analisar os utilizadores atribuídos à função ${roleName}.`;
        const processingText = kind === 'transactions'
            ? `A consultar as transações atribuídas à função no SAP ${asiPfcgSystem}...`
            : `A consultar os utilizadores atribuídos à função no SAP ${asiPfcgSystem}...`;
        const endpoint = kind === 'transactions'
            ? '/api/salsa-it-agent/pfcg/transactions/analyze'
            : '/api/salsa-it-agent/pfcg/users/analyze';

        asiAppendMessage(asiCreateMessage('user', userText));
        const processingMessage = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch(endpoint, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({ role_name: roleName, system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                const detail = data && typeof data.detail === 'string' ? data.detail : '';
                throw new Error(detail || `Erro HTTP ${response.status}`);
            }

            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            await asiPollPfcgSubAnalysis(jobId, roleName, processingMessage.id, kind);
        } catch (error) {
            const failMessage = asiPfcgSubAnalysisFailMessage(kind);
            asiUpdateMessage(processingMessage.id, {
                text: failMessage,
                html: asiBuildPfcgErrorHtml(failMessage),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
        }
    }

    function asiStartPfcgRoleTransactionsAnalysis() {
        return asiStartPfcgRoleSubAnalysis('transactions');
    }

    function asiStartPfcgRoleUsersAnalysis() {
        return asiStartPfcgRoleSubAnalysis('users');
    }

    function asiHandlePfcgRoleBack() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiStopPfcgSubPolling();

        const isComposta = (asiConversationState.subprocesso && asiConversationState.subprocesso.includes('PFCG_COMPOSTA')) || asiConversationState.actionId === 'pfcg-composta-analyze';
        const parentId = isComposta ? 'pfcg-composta' : 'pfcg-create';
        const labelBack = isComposta ? 'Quero voltar às opções da Função Composta.' : 'Quero voltar às opções do Perfil de Autorização.';
        asiAppendMessage(asiCreateMessage('user', labelBack));

        const parentNode = asiFindQuickAction(parentId);
        const children = parentNode && Array.isArray(parentNode.children) ? parentNode.children : [];
        asiAppendMessage(asiCreateMessage('assistant', 'Como deseja prosseguir?', {
            actions: children,
            actionLevel: 2,
            parentActionId: parentId,
            selectionGroupKey: parentId
        }));

        asiConversationState = {
            ...asiConversationState,
            awaitingInput: '',
            pendingJobId: '',
            pendingRoleName: '',
            pendingMessageId: '',
            isBusy: false
        };
        asiUpdateComposerState();
    }

    function asiPresentConfiguracoesMenu() {
        const configAction = asiFindQuickAction('configuracoes', salsaAgentActions);
        const text = (configAction && configAction.followupText) || 'Escolha uma opção de Configurações:';
        const actions = (configAction && Array.isArray(configAction.children)) ? configAction.children : [];
        asiAppendMessage(asiCreateMessage('assistant', text, {
            breadcrumb: ['Configurações'],
            actions: actions,
            actionLevel: 1,
            parentActionId: 'configuracoes',
            selectionGroupKey: 'configuracoes'
        }));
    }

    function asiHandlePfcgRoleBackToCard() {
        if (!asiPfcgRoleState || !asiPfcgRoleState.role) {
            asiAppendMessage(asiCreateMessage(
                'assistant',
                'Não foi possível recuperar os dados da função analisada. Volte a analisar a função.'
            ));
            return;
        }

        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        asiAppendMessage(asiCreateMessage('assistant', 'A função já existe em PRD.', {
            html: asiBuildPfcgSuccessHtml({ status: 'EXISTE', ...asiPfcgRoleState }),
            wide: true,
            actions: ASI_PFCG_ROLE_RESULT_ACTIONS,
            actionLevel: 0,
            parentActionId: '',
            selectionGroupKey: '__pfcg_role_result__'
        }));
    }

    function asiStopPfcgIndividualPolling() {
        if (asiPfcgIndividualPollingTimer) {
            clearInterval(asiPfcgIndividualPollingTimer);
            asiPfcgIndividualPollingTimer = null;
        }
        asiPfcgIndividualPollingInFlight = false;
    }

    function asiStartPfcgCompostaIndividualCreate() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        asiConversationState = {
            ...asiConversationState,
            pfcgCreateIsComposta: true,
            pfcgCreateRoleName: '',
            pfcgCreateDescription: '',
            pfcgCreateChildRoles: [],
            pfcgCreateTransportMode: '',
            pfcgCreateTransportRequestNumber: '',
            pfcgCreateTransportRequestDescription: '',
            pfcgCreatePreviewJobId: '',
            awaitingInput: ASI_PFCG_COMPOSTA_ROLE_NAME_INPUT,
            isBusy: false
        };
        asiAppendMessage(asiCreateMessage(
            'assistant',
            'Envie o Nome da Função Composta que vamos criar'
        ));
        asiUpdateComposerState();
        const { input } = asiGetElements();
        if (input) input.focus();
    }

    function asiStartPfcgIndividualCreate() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        asiConversationState = {
            ...asiConversationState,
            pfcgCreateIsComposta: false,
            pfcgCreateRoleName: '',
            pfcgCreateDescription: '',
            pfcgCreateTcodes: [],
            pfcgCreateTransportMode: '',
            pfcgCreateTransportRequestNumber: '',
            pfcgCreateTransportRequestDescription: '',
            pfcgCreatePreviewJobId: '',
            awaitingInput: ASI_PFCG_INDIVIDUAL_ROLE_NAME_INPUT,
            isBusy: false
        };
        asiAppendMessage(asiCreateMessage(
            'assistant',
            'Envie o Nome da Função Simples que vamos criar'
        ));
        asiUpdateComposerState();
        const { input } = asiGetElements();
        if (input) input.focus();
    }

    function asiStopPfcgCreateExistsCheck() {
        if (asiPfcgCreateExistsCheckTimer) {
            clearInterval(asiPfcgCreateExistsCheckTimer);
            asiPfcgCreateExistsCheckTimer = null;
        }
        asiPfcgCreateExistsCheckInFlight = false;
    }

    // Antes de pedir a descrição do Perfil de Autorização (Função Simples > Preparar
    // criação > Criar Individualmente), confirma no sistema já indicado na conversa
    // (asiPfcgSystem) se a função já existe. Se existir, avisa e não avança (volta a
    // pedir o nome); se não existir, confirma que pode ser criada e segue para a
    // descrição. Reutiliza o mesmo job de análise (pfcg_role_analysis) usado no
    // fluxo "Analisar".
    async function asiCheckPfcgRoleExistsForCreate(roleName) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) {
            // Mantém o utilizador no fluxo: volta a pedir o nome em vez de deixar
            // a conversa parada depois do aviso de worker desligado.
            asiStartPfcgIndividualCreate();
            return;
        }

        const processingMessage = asiCreateMessage(
            'assistant',
            `A verificar se ${roleName} já existe em ${asiPfcgSystem}...`,
            {
                html: asiBuildPfcgGenericProcessingHtml(`A verificar se ${roleName} já existe em ${asiPfcgSystem}...`),
                isProcessing: true
            }
        );
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/analyze', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ role_name: roleName, system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }
            await asiPollPfcgCreateExistsCheck(jobId, roleName, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível verificar se ${roleName} já existe em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(`Não foi possível verificar se ${roleName} já existe em ${asiPfcgSystem}.`),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            asiStartPfcgIndividualCreate();
        }
    }

    async function asiPollPfcgCreateExistsCheck(jobId, roleName, messageId) {
        const startedAt = Date.now();

        asiStopPfcgCreateExistsCheck();
        return new Promise((resolve) => {
            asiPfcgCreateExistsCheckTimer = setInterval(async () => {
                if (asiPfcgCreateExistsCheckInFlight) return;
                if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                    asiStopPfcgCreateExistsCheck();
                    asiUpdateMessage(messageId, {
                        text: 'A verificação está a demorar mais do que o esperado.',
                        html: asiBuildPfcgErrorHtml(
                            'A verificação está a demorar mais do que o esperado.',
                            'Verifique se o worker Windows está ativo e tente novamente.'
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    asiStartPfcgIndividualCreate();
                    resolve();
                    return;
                }

                asiPfcgCreateExistsCheckInFlight = true;
                try {
                    const response = await fetch(`/api/salsa-it-agent/pfcg/analyze/${encodeURIComponent(jobId)}`, {
                        method: 'GET',
                        headers: { 'Accept': 'application/json' }
                    });
                    const data = await response.json().catch(() => ({}));
                    if (!response.ok) {
                        throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                    }
                    if (data.state === 'pending' || data.state === 'running') {
                        return;
                    }

                    asiStopPfcgCreateExistsCheck();

                    const result = data && data.state === 'succeeded' && typeof data.result === 'object' ? data.result : null;
                    if (!result || result.ok !== true) {
                        const safeDetail = result && typeof result.message === 'string' ? result.message : (data.message || '');
                        asiUpdateMessage(messageId, {
                            text: `Não foi possível verificar se ${roleName} já existe em ${asiPfcgSystem}.`,
                            html: asiBuildPfcgErrorHtml(`Não foi possível verificar se ${roleName} já existe em ${asiPfcgSystem}.`, safeDetail),
                            isProcessing: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false };
                        asiUpdateComposerState();
                        asiStartPfcgIndividualCreate();
                        resolve();
                        return;
                    }

                    if (result.status === 'EXISTE') {
                        asiUpdateMessage(messageId, {
                            text: `A função ${roleName} já existe em ${asiPfcgSystem}.`,
                            html: asiBuildPfcgErrorHtml(
                                `A função ${roleName} já existe em ${asiPfcgSystem}.`,
                                'Não é possível criar novamente. Indique outro nome para o Perfil de Autorização.'
                            ),
                            isProcessing: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false };
                        asiUpdateComposerState();
                        asiStartPfcgIndividualCreate();
                        resolve();
                        return;
                    }

                    asiLastAnalyzedPfcgRole = roleName;
                    asiConversationState = {
                        ...asiConversationState,
                        pfcgCreateRoleName: roleName,
                        pfcgCreateDescription: '',
                        awaitingInput: ASI_PFCG_INDIVIDUAL_DESCRIPTION_INPUT,
                        isBusy: false
                    };
                    asiUpdateMessage(messageId, {
                        text: `A função ${roleName} não existe em ${asiPfcgSystem} e pode ser criada.`,
                        // Bug real (2026-09-04): esta mensagem foi criada com `html` do spinner
                        // (asiBuildPfcgGenericProcessingHtml) e o renderizador (asiRenderMessages)
                        // dá sempre prioridade a `msg.html` sobre `msg.text`. Sem limpar aqui, a
                        // mensagem ficava visualmente presa em "A verificar..." para sempre, mesmo
                        // com o job já terminado com sucesso e a pergunta seguinte já adicionada.
                        html: '',
                        isProcessing: false
                    });
                    asiAppendMessage(asiCreateMessage(
                        'assistant',
                        'Qual é a descrição do Perfil de Autorização?'
                    ));
                    asiUpdateComposerState();
                    const { input } = asiGetElements();
                    if (input) input.focus();
                    resolve();
                } catch (error) {
                    asiStopPfcgCreateExistsCheck();
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível verificar se ${roleName} já existe em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(`Não foi possível verificar se ${roleName} já existe em ${asiPfcgSystem}.`),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    asiStartPfcgIndividualCreate();
                    resolve();
                } finally {
                    asiPfcgCreateExistsCheckInFlight = false;
                }
            }, ASI_PFCG_POLL_INTERVAL_MS);
        });
    }

    async function asiPollPfcgIndividualPreview(jobId, messageId) {
        const startedAt = Date.now();

        asiStopPfcgIndividualPolling();
        asiPfcgIndividualPollingTimer = setInterval(async () => {
            if (asiPfcgIndividualPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgIndividualPolling();
                asiUpdateMessage(messageId, {
                    text: 'A pré-visualização está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A pré-visualização está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                asiUpdateComposerState();
                return;
            }

            asiPfcgIndividualPollingInFlight = true;
            try {
                const pollPreviewUrl = asiConversationState.pfcgCreateIsComposta
                    ? `/api/salsa-it-agent/pfcg/composta/preview/${encodeURIComponent(jobId)}`
                    : `/api/salsa-it-agent/pfcg/create/rfc/preview/${encodeURIComponent(jobId)}`;
                const response = await fetch(pollPreviewUrl, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }

                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgIndividualPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível concluir a pré-visualização da criação em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(
                            `Não foi possível concluir a pré-visualização da criação em ${asiPfcgSystem}.`,
                            data.message || ''
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                    asiUpdateComposerState();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : null;
                if (!result || result.ok !== true) {
                    const safeDetail = result && typeof result.message === 'string' ? result.message : '';
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível preparar a criação em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(`Não foi possível preparar a criação em ${asiPfcgSystem}.`, safeDetail),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                    asiUpdateComposerState();
                    return;
                }

                asiUpdateMessage(messageId, {
                    text: `Confirme os dados antes de criar a função em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgIndividualPreviewHtml(result),
                    isProcessing: false,
                    wide: true,
                    actions: [ASI_PFCG_INDIVIDUAL_BACK_ACTION, ASI_PFCG_INDIVIDUAL_CONFIRM_ACTION],
                    actionLevel: 0,
                    parentActionId: '',
                    selectionGroupKey: '__pfcg_individual_preview__'
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } catch (error) {
                asiStopPfcgIndividualPolling();
                asiUpdateMessage(messageId, {
                    text: `Não foi possível concluir a pré-visualização da criação em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgErrorHtml(`Não foi possível concluir a pré-visualização da criação em ${asiPfcgSystem}.`),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                asiUpdateComposerState();
            } finally {
                asiPfcgIndividualPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    function asiStopPfcgTransportSearchPolling() {
        if (asiPfcgTransportSearchPollingTimer) {
            clearInterval(asiPfcgTransportSearchPollingTimer);
            asiPfcgTransportSearchPollingTimer = null;
        }
        asiPfcgTransportSearchPollingInFlight = false;
    }

    function asiAskPfcgTransportMode() {
        asiAppendMessage(asiCreateMessage(
            'assistant',
            `Deseja utilizar ordem de transporte em ${asiPfcgSystem}?`,
            {
                // Bug real (2026-09-04): faltava aqui uma opção de "← Voltar" — o utilizador
                // ficava sem forma de corrigir a descrição/transações já indicadas nem de
                // sair deste ecrã sem escolher um dos 3 modos de transporte. Reutiliza o
                // mesmo botão/handler do "Voltar" da pré-visualização (reinicia o fluxo de
                // criação individual desde o nome da função).
                actions: [ASI_PFCG_INDIVIDUAL_BACK_ACTION, ASI_PFCG_TRANSPORT_LOCAL_ACTION, ASI_PFCG_TRANSPORT_CREATE_ACTION, ASI_PFCG_TRANSPORT_EXISTING_ACTION],
                actionLevel: 0,
                parentActionId: '',
                selectionGroupKey: '__pfcg_transport_mode__'
            }
        ));
        asiConversationState = { ...asiConversationState, isBusy: false };
        asiUpdateComposerState();
    }

    function asiSelectPfcgTransportLocal() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiAppendMessage(asiCreateMessage('user', 'Sem transporte (Local)'));
        asiConversationState = {
            ...asiConversationState,
            pfcgCreateTransportMode: 'LOCAL',
            pfcgCreateTransportRequestNumber: '',
            pfcgCreateTransportRequestDescription: '',
            isBusy: true
        };
        asiUpdateComposerState();
        asiStartPfcgIndividualPreview();
    }

    function asiAskPfcgTransportCreateDescription() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiAppendMessage(asiCreateMessage('user', 'Criar nova Request'));
        asiConversationState = {
            ...asiConversationState,
            awaitingInput: ASI_PFCG_TRANSPORT_CREATE_DESCRIPTION_INPUT,
            isBusy: false
        };
        asiAppendMessage(asiCreateMessage(
            'assistant',
            `Envie a descrição/nome para a nova Request de transporte a criar em ${asiPfcgSystem}:`
        ));
        asiUpdateComposerState();
        const { input } = asiGetElements();
        if (input) input.focus();
    }

    function asiBuildPfcgTransportListHtml(result) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const requests = Array.isArray(result.requests) ? result.requests : [];
        const count = Number(result.requests_count != null ? result.requests_count : requests.length);
        const bodyHtml = requests.length
            ? requests.map((item) => {
                const requestNumber = String(item.request || '');
                const onclickArg = escapeHtml(JSON.stringify(requestNumber));
                return `
                    <tr>
                        <td>${escapeHtml(requestNumber)}</td>
                        <td>${escapeHtml(item.description || '-')}</td>
                        <td>${escapeHtml(item.target_system || '-')}</td>
                        <td><button type="button" class="btn btn-primary" style="padding:3px 10px;font-size:11px;border-radius:6px;" onclick="asiSelectPfcgTransportRequest(${onclickArg})">Selecionar</button></td>
                    </tr>
                `;
            }).join('')
            : `<tr><td colspan="4" class="asi-pfcg-list-empty">Não foram encontradas Requests abertas para este utilizador em ${asiPfcgSystem}.</td></tr>`;

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#16a34a;">Requests abertas em ${asiPfcgSystem} (${count})</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-list-wrap">
                        <div class="asi-pfcg-list-scroll">
                            <table class="asi-pfcg-list-table">
                                <thead>
                                    <tr><th>Request</th><th>Descrição</th><th>Sistema</th><th></th></tr>
                                </thead>
                                <tbody>${bodyHtml}</tbody>
                            </table>
                        </div>
                    </div>
                </div>
            </div>
        `;
    }

    function asiSelectPfcgTransportRequest(requestNumber) {
        const normalized = String(requestNumber || '').trim();
        if (!normalized) return;
        asiStopPfcgTransportSearchPolling();
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiAppendMessage(asiCreateMessage('user', `Usar a Request ${normalized}`));

        if (Array.isArray(asiConversationState.pfcgDeleteBulkRoleNames) && asiConversationState.pfcgDeleteBulkRoleNames.length) {
            asiConversationState = {
                ...asiConversationState,
                pfcgDeleteBulkTransportMode: 'EXISTING_REQUEST',
                pfcgDeleteBulkTransportRequestNumber: normalized,
                pfcgDeleteBulkTransportRequestDescription: '',
                isBusy: true
            };
            asiUpdateComposerState();
            asiStartPfcgBulkDeletePreview();
            return;
        }

        if (asiConversationState.pfcgDeleteRoleName) {
            asiConversationState = {
                ...asiConversationState,
                pfcgDeleteTransportMode: 'EXISTING_REQUEST',
                pfcgDeleteTransportRequestNumber: normalized,
                pfcgDeleteTransportRequestDescription: '',
                isBusy: true
            };
            asiUpdateComposerState();
            asiStartPfcgDeletePreview();
            return;
        }

        asiConversationState = {
            ...asiConversationState,
            pfcgCreateTransportMode: 'EXISTING_REQUEST',
            pfcgCreateTransportRequestNumber: normalized,
            pfcgCreateTransportRequestDescription: '',
            isBusy: true
        };
        asiUpdateComposerState();
        asiStartPfcgIndividualPreview();
    }

    async function asiPollPfcgTransportSearch(jobId, messageId) {
        const startedAt = Date.now();

        asiStopPfcgTransportSearchPolling();
        asiPfcgTransportSearchPollingTimer = setInterval(async () => {
            if (asiPfcgTransportSearchPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgTransportSearchPolling();
                asiUpdateMessage(messageId, {
                    text: 'A procura de Requests está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A procura de Requests está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo e tente novamente.'
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                return;
            }

            asiPfcgTransportSearchPollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/transport/search/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }

                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgTransportSearchPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível concluir a procura de Requests em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(`Não foi possível concluir a procura de Requests em ${asiPfcgSystem}.`, data.message || ''),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : null;
                if (!result || result.ok !== true) {
                    const safeDetail = result && typeof result.message === 'string' ? result.message : '';
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível obter as Requests de transporte em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(`Não foi possível obter as Requests de transporte em ${asiPfcgSystem}.`, safeDetail),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                asiUpdateMessage(messageId, {
                    text: 'Selecione a Request de transporte a utilizar.',
                    html: asiBuildPfcgTransportListHtml(result),
                    isProcessing: false,
                    wide: true,
                    actions: [ASI_PFCG_TRANSPORT_BACK_ACTION],
                    actionLevel: 0,
                    parentActionId: '',
                    selectionGroupKey: '__pfcg_transport_list__'
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } catch (error) {
                asiStopPfcgTransportSearchPolling();
                asiUpdateMessage(messageId, {
                    text: `Não foi possível concluir a procura de Requests em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgErrorHtml(`Não foi possível concluir a procura de Requests em ${asiPfcgSystem}.`),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } finally {
                asiPfcgTransportSearchPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiStartPfcgTransportSearch() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiAppendMessage(asiCreateMessage('user', 'Usar Request existente'));

        const processingMessage = asiCreateMessage('assistant', `A procurar Requests de transporte abertas em ${asiPfcgSystem}...`, {
            html: asiBuildPfcgGenericProcessingHtml(`A procurar Requests de transporte abertas em ${asiPfcgSystem}...`),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/transport/search', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({ system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }

            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            await asiPollPfcgTransportSearch(jobId, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível procurar as Requests de transporte em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível procurar as Requests de transporte em ${asiPfcgSystem}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
        }
    }

    async function asiStartPfcgIndividualPreview() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const roleName = String(asiConversationState.pfcgCreateRoleName || '').trim();
        const description = String(asiConversationState.pfcgCreateDescription || '').trim();
        const tcodes = Array.isArray(asiConversationState.pfcgCreateTcodes) ? asiConversationState.pfcgCreateTcodes : [];

        const processingMessage = asiCreateMessage('assistant', `A validar os dados em ${asiPfcgSystem}...`, {
            html: asiBuildPfcgGenericProcessingHtml(`A validar função, descrição e transações em ${asiPfcgSystem}...`),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = {
            ...asiConversationState,
            pfcgCreateMessageId: processingMessage.id,
            isBusy: true
        };
        asiUpdateComposerState();

        try {
            const previewEndpoint = asiConversationState.pfcgCreateIsComposta ? '/api/salsa-it-agent/pfcg/composta/preview' : '/api/salsa-it-agent/pfcg/create/rfc/preview';
            const previewBody = asiConversationState.pfcgCreateIsComposta
                ? {
                    role_name: roleName,
                    description,
                    child_roles: Array.isArray(asiConversationState.pfcgCreateChildRoles) ? asiConversationState.pfcgCreateChildRoles : [],
                    transport_mode: String(asiConversationState.pfcgCreateTransportMode || 'LOCAL').trim().toUpperCase(),
                    request_number: String(asiConversationState.pfcgCreateTransportRequestNumber || '').trim(),
                    request_description: String(asiConversationState.pfcgCreateTransportRequestDescription || '').trim()
                }
                : {
                    role_name: roleName,
                    description,
                    tcodes,
                    transport_mode: String(asiConversationState.pfcgCreateTransportMode || 'LOCAL').trim().toUpperCase(),
                    request_number: String(asiConversationState.pfcgCreateTransportRequestNumber || '').trim(),
                    request_description: String(asiConversationState.pfcgCreateTransportRequestDescription || '').trim()
                };
            previewBody.system = asiPfcgSystem;
            const response = await fetch(previewEndpoint, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify(previewBody)
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }

            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgCreatePreviewJobId: jobId,
                isBusy: true
            };
            asiUpdateComposerState();
            await asiPollPfcgIndividualPreview(jobId, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível preparar a pré-visualização da criação em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível preparar a pré-visualização da criação em ${asiPfcgSystem}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    function asiHandlePfcgIndividualBack() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiStopPfcgIndividualPolling();
        asiAppendMessage(asiCreateMessage('user', 'Quero rever os dados da criação individual.'));
        asiStartPfcgIndividualCreate();
    }

    async function asiPollPfcgIndividualConfirm(jobId, messageId) {
        const startedAt = Date.now();

        asiStopPfcgIndividualPolling();
        asiPfcgIndividualPollingTimer = setInterval(async () => {
            if (asiPfcgIndividualPollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgIndividualPolling();
                asiUpdateMessage(messageId, {
                    text: 'A criação está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A criação está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo antes de repetir a operação.'
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                return;
            }

            asiPfcgIndividualPollingInFlight = true;
            try {
                const pollConfirmUrl = asiConversationState.pfcgCreateIsComposta
                    ? `/api/salsa-it-agent/pfcg/composta/confirm/${encodeURIComponent(jobId)}`
                    : `/api/salsa-it-agent/pfcg/create/rfc/confirm/${encodeURIComponent(jobId)}`;
                const response = await fetch(pollConfirmUrl, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }

                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgIndividualPolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível concluir a criação da função em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(
                            `Não foi possível concluir a criação da função em ${asiPfcgSystem}.`,
                            data.message || ''
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : {};
                const ok = result.ok === true;

                asiUpdateMessage(messageId, {
                    text: ok
                        ? `Função ${result.role} criada com sucesso em ${asiPfcgSystem}.`
                        : `Não foi possível concluir a criação da função em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgIndividualResultHtml(result),
                    isProcessing: false,
                    wide: true
                });
                asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                asiUpdateComposerState();
                setTimeout(() => {
                    asiPresentConfiguracoesMenu();
                }, 400);
            } catch (error) {
                asiStopPfcgIndividualPolling();
                asiUpdateMessage(messageId, {
                    text: `Não foi possível concluir a criação da função em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgErrorHtml(`Não foi possível concluir a criação da função em ${asiPfcgSystem}.`),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } finally {
                asiPfcgIndividualPollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiHandlePfcgIndividualConfirm() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const previewJobId = String(asiConversationState.pfcgCreatePreviewJobId || '').trim();
        if (!previewJobId) {
            asiAppendMessage(asiCreateMessage(
                'assistant',
                'Não foi possível localizar a pré-visualização. Repita a preparação da criação individual.'
            ));
            return;
        }

        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        asiAppendMessage(asiCreateMessage('user', 'Confirmar criação'));
        const processingMessage = asiCreateMessage('assistant', `A criar a função em ${asiPfcgSystem} via RFC...`, {
            html: asiBuildPfcgGenericProcessingHtml(`A criar a função em ${asiPfcgSystem} via RFC...`),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const confirmUrl = asiConversationState.pfcgCreateIsComposta ? '/api/salsa-it-agent/pfcg/composta/confirm' : '/api/salsa-it-agent/pfcg/create/rfc/confirm';
            const response = await fetch(confirmUrl, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({ preview_job_id: previewJobId })
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }

            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            await asiPollPfcgIndividualConfirm(jobId, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível concluir a criação da função em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível concluir a criação da função em ${asiPfcgSystem}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    function asiStartUserCreate() {
        if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
        asiStopUserCreatePolling();

        asiConversationState = {
            ...asiConversationState,
            userCreatePernr: '',
            userCreateUsername: '',
            userCreateFirstName: '',
            userCreateLastName: '',
            userCreateEmail: '',
            userCreateRoles: [],
            userCreateDepartment: '',
            userCreateFunction: '',
            userCreatePreviewJobId: '',
            userCreateMessageId: '',
            awaitingInput: ASI_USER_CREATE_PERNR_INPUT,
            isBusy: false
        };
        asiAppendMessage(asiCreateMessage('assistant', 'Qual é o número de colaborador (PERNR)? Vou buscar nome, apelido e email nos dados de RH (PRD).'));
        asiUpdateComposerState();
        const { input } = asiGetElements();
        if (input) input.focus();
    }

    function asiStopUserCreatePolling() {
        if (asiUserCreatePollingTimer) {
            clearInterval(asiUserCreatePollingTimer);
            asiUserCreatePollingTimer = null;
        }
        asiUserCreatePollingInFlight = false;
    }

    function asiBuildUserCreatePreviewHtml(result) {
        asiEnsurePfcgResultStyles();
        const roles = Array.isArray(result.roles) ? result.roles : [];
        const rowFields = [
            asiBuildPfcgResultField('Ambiente', result.environment || asiPfcgSystem),
            asiBuildPfcgResultField('Utilizador', result.username, 'asi-pfcg-result-value--nowrap'),
            asiBuildPfcgResultField('Nome', `${result.first_name || ''} ${result.last_name || ''}`.trim()),
            asiBuildPfcgResultField('Email', result.email || '(sem email)'),
            asiBuildPfcgResultField('Tipo', result.ustyp),
            asiBuildPfcgResultField('Grupo', result.group || '(vazio)'),
            asiBuildPfcgResultField('Válido de', result.valid_from),
            asiBuildPfcgResultField('Válido até', result.valid_to || 'Sem limite'),
            asiBuildPfcgResultField('Senha inicial', result.password_source),
            asiBuildPfcgResultField('Departamento', result.department || '-'),
            asiBuildPfcgResultField('Função', result.function || '-'),
            asiBuildPfcgResultField('Funções PFCG', roles.length ? roles.join(', ') : '(Nenhuma)', '', true)
        ].join('');

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#f59e0b;">⚠ Confirme antes de criar em ${asiPfcgSystem}</div>
                    <span class="asi-pfcg-result-pill asi-pfcg-result-pill--warning">PREVIEW</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${rowFields}
                    </div>
                    <div class="asi-pfcg-result-note">Esta ação cria um utilizador real em ${asiPfcgSystem} via RFC (sem SAP GUI, sem CUA). Reveja os dados antes de confirmar.</div>
                </div>
            </div>
        `;
    }

    function asiBuildUserCreateResultHtml(result) {
        asiEnsurePfcgResultStyles();
        const ok = result.ok === true;
        const status = String(result.status || (ok ? 'CREATED' : 'ERROR'));
        const isPartial = status === 'CREATED_PARTIAL';
        const accent = ok ? '#16a34a' : (isPartial ? '#f59e0b' : '#dc2626');
        const heading = ok
            ? (isPartial ? `⚠ Utilizador criado com ressalvas em ${asiPfcgSystem}` : `✓ Utilizador criado em ${asiPfcgSystem}`)
            : `✗ Falha na criação em ${asiPfcgSystem}`;
        const pillClass = ok ? 'asi-pfcg-result-pill--success' : 'asi-pfcg-result-pill--warning';

        const rolesAssigned = Array.isArray(result.roles_assigned) ? result.roles_assigned : [];
        const rolesMissing = Array.isArray(result.roles_missing) ? result.roles_missing : [];

        const rowFields = ok
            ? [
                asiBuildPfcgResultField('Ambiente', result.environment || asiPfcgSystem),
                asiBuildPfcgResultField('Utilizador', result.username, 'asi-pfcg-result-value--nowrap'),
                asiBuildPfcgResultField('Nome', `${result.first_name || ''} ${result.last_name || ''}`.trim()),
                asiBuildPfcgResultField('Email', result.email || '(sem email)'),
                asiBuildPfcgResultField('Departamento', result.department || '-'),
                asiBuildPfcgResultField('Função', result.function || '-'),
                asiBuildPfcgResultField('Funções atribuídas', rolesAssigned.length ? rolesAssigned.join(', ') : '(Nenhuma)', '', true),
                asiBuildPfcgResultField('Funções não atribuídas', rolesMissing.length ? rolesMissing.join(', ') : '', '', true)
            ].join('')
            : [
                asiBuildPfcgResultField('Ambiente', result.environment || asiPfcgSystem),
                asiBuildPfcgResultField('Utilizador', result.username, 'asi-pfcg-result-value--nowrap'),
                asiBuildPfcgResultField('Tipo de erro', result.error_type, '', true)
            ].join('');

        const message = result.message
            ? `<div class="asi-pfcg-result-note">${escapeHtml(String(result.message))}</div>`
            : '';

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${accent};">${heading}</div>
                    <span class="asi-pfcg-result-pill ${pillClass}">${escapeHtml(status)}</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${rowFields}
                    </div>
                    ${message}
                </div>
            </div>
        `;
    }

    function asiBuildUserLockActionResultHtml(result, options = {}) {
        asiEnsurePfcgResultStyles();
        const ok = result.ok === true;
        const status = String(result.status || (ok ? 'CHANGED' : 'ERROR'));
        const accent = ok ? '#16a34a' : '#dc2626';
        const successTitle = options.successTitle || `Senha alterada em ${asiPfcgSystem}`;
        const failureTitle = options.failureTitle || `Falha na alteração de senha em ${asiPfcgSystem}`;
        const heading = ok
            ? `✓ ${successTitle}`
            : `✗ ${failureTitle}`;
        const pillClass = ok ? 'asi-pfcg-result-pill--success' : 'asi-pfcg-result-pill--warning';

        const successFields = [
                asiBuildPfcgResultField('Ambiente', result.environment || asiPfcgSystem),
                asiBuildPfcgResultField('Utilizador', result.username, 'asi-pfcg-result-value--nowrap')
            ];
        if (Object.prototype.hasOwnProperty.call(result, 'password_source')) {
            successFields.push(asiBuildPfcgResultField('Origem da senha', result.password_source || '-'));
        }
        if (Object.prototype.hasOwnProperty.call(result, 'lock_status')) {
            successFields.push(asiBuildPfcgResultField('Estado do bloqueio', result.lock_status || '-'));
        }
        if (Object.prototype.hasOwnProperty.call(result, 'failed_logon_count')) {
            successFields.push(asiBuildPfcgResultField(
                'Tentativas incorretas',
                result.failed_logon_count === null || typeof result.failed_logon_count === 'undefined'
                    ? '-'
                    : String(result.failed_logon_count)
            ));
        }
        if (Object.prototype.hasOwnProperty.call(result, 'uflag')) {
            successFields.push(asiBuildPfcgResultField('UFLAG', result.uflag || '0', 'asi-pfcg-result-value--nowrap'));
        }

        const rowFields = ok
            ? successFields.join('')
            : [
                asiBuildPfcgResultField('Ambiente', result.environment || asiPfcgSystem),
                asiBuildPfcgResultField('Utilizador', result.username, 'asi-pfcg-result-value--nowrap'),
                asiBuildPfcgResultField('Tipo de erro', result.error_type, '', true)
            ].join('');

        const message = result.message
            ? `<div class="asi-pfcg-result-note">${escapeHtml(String(result.message))}</div>`
            : '';

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${accent};">${heading}</div>
                    <span class="asi-pfcg-result-pill ${pillClass}">${escapeHtml(status)}</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid">
                        ${rowFields}
                    </div>
                    ${message}
                </div>
            </div>
        `;
    }

    function asiBuildUserPasswordChangeResultHtml(result) {
        const isUnlocked = result && result.status === 'PASSWORD_CHANGED_AND_UNLOCKED';
        return asiBuildUserLockActionResultHtml(result, {
            successTitle: isUnlocked
                ? `Senha alterada e utilizador desbloqueado em ${asiPfcgSystem}`
                : `Senha alterada em ${asiPfcgSystem}`,
            failureTitle: `Falha na alteração de senha em ${asiPfcgSystem}`
        });
    }

    function asiBuildUserUnlockResultHtml(result) {
        return asiBuildUserLockActionResultHtml(result, {
            successTitle: `Utilizador desbloqueado em ${asiPfcgSystem}`,
            failureTitle: `Falha no desbloqueio em ${asiPfcgSystem}`
        });
    }

    async function asiPollUserPasswordChange(jobId, messageId) {
        const startedAt = Date.now();

        asiStopUserCreatePolling();
        return new Promise((resolve) => {
            asiUserCreatePollingTimer = setInterval(async () => {
                if (asiUserCreatePollingInFlight) return;
                if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                    asiStopUserCreatePolling();
                    asiUpdateMessage(messageId, {
                        text: 'A alteração de senha está a demorar mais do que o esperado.',
                        html: asiBuildPfcgErrorHtml(
                            'A alteração de senha está a demorar mais do que o esperado.',
                            'Verifique se o worker Windows está ativo antes de repetir a operação.'
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    resolve();
                    return;
                }

                asiUserCreatePollingInFlight = true;
                try {
                    const response = await fetch(`/api/salsa-it-agent/user/password/change/${encodeURIComponent(jobId)}`, {
                        method: 'GET',
                        headers: { 'Accept': 'application/json' }
                    });
                    const data = await response.json().catch(() => ({}));

                    if (!response.ok) {
                        throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                    }

                    if (data.state === 'pending' || data.state === 'running') {
                        return;
                    }

                    asiStopUserCreatePolling();

                    if (data.state === 'failed') {
                        asiUpdateMessage(messageId, {
                            text: `Não foi possível alterar a senha em ${asiPfcgSystem}.`,
                            html: asiBuildPfcgErrorHtml(
                                `Não foi possível alterar a senha em ${asiPfcgSystem}.`,
                                data.message || ''
                            ),
                            isProcessing: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false };
                        asiUpdateComposerState();
                        resolve();
                        return;
                    }

                    const result = data && typeof data.result === 'object' ? data.result : {};
                    const ok = result.ok === true;

                    const isUnlocked = result && result.status === 'PASSWORD_CHANGED_AND_UNLOCKED';

                    asiUpdateMessage(messageId, {
                        text: ok
                            ? (isUnlocked
                                ? `Senha alterada e utilizador ${result.username} desbloqueado com sucesso em ${asiPfcgSystem}.`
                                : `Senha do utilizador ${result.username} alterada com sucesso em ${asiPfcgSystem}.`)
                            : `Não foi possível alterar a senha em ${asiPfcgSystem}.`,
                        html: asiBuildUserPasswordChangeResultHtml(result),
                        isProcessing: false,
                        wide: true
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                    asiUpdateComposerState();
                    setTimeout(() => {
                        asiPresentConfiguracoesMenu();
                    }, 400);
                    resolve();
                } catch (error) {
                    asiStopUserCreatePolling();
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível alterar a senha em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(`Não foi possível alterar a senha em ${asiPfcgSystem}.`, error.message || ''),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    resolve();
                } finally {
                    asiUserCreatePollingInFlight = false;
                }
            }, ASI_PFCG_POLL_INTERVAL_MS);
        });
    }

    async function asiStartUserPasswordChange(username) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }

        const processingMessage = asiCreateMessage('assistant', `A alterar a senha de ${username} em ${asiPfcgSystem} via RFC...`, {
            html: asiBuildPfcgGenericProcessingHtml(`A alterar a senha de ${username} em ${asiPfcgSystem} via RFC...`),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/user/password/change', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ username, system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }
            await asiPollUserPasswordChange(jobId, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível alterar a senha de ${username} em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível alterar a senha de ${username} em ${asiPfcgSystem}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    async function asiPollUserUnlock(jobId, messageId) {
        const startedAt = Date.now();

        asiStopUserCreatePolling();
        return new Promise((resolve) => {
            asiUserCreatePollingTimer = setInterval(async () => {
                if (asiUserCreatePollingInFlight) return;
                if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                    asiStopUserCreatePolling();
                    asiUpdateMessage(messageId, {
                        text: 'O desbloqueio está a demorar mais do que o esperado.',
                        html: asiBuildPfcgErrorHtml(
                            'O desbloqueio está a demorar mais do que o esperado.',
                            'Verifique se o worker Windows está ativo antes de repetir a operação.'
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    resolve();
                    return;
                }

                asiUserCreatePollingInFlight = true;
                try {
                    const response = await fetch(`/api/salsa-it-agent/user/unlock/${encodeURIComponent(jobId)}`, {
                        method: 'GET',
                        headers: { 'Accept': 'application/json' }
                    });
                    const data = await response.json().catch(() => ({}));

                    if (!response.ok) {
                        throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                    }

                    if (data.state === 'pending' || data.state === 'running') {
                        return;
                    }

                    asiStopUserCreatePolling();

                    if (data.state === 'failed') {
                        asiUpdateMessage(messageId, {
                            text: `Não foi possível desbloquear o utilizador em ${asiPfcgSystem}.`,
                            html: asiBuildPfcgErrorHtml(
                                `Não foi possível desbloquear o utilizador em ${asiPfcgSystem}.`,
                                data.message || ''
                            ),
                            isProcessing: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false };
                        asiUpdateComposerState();
                        resolve();
                        return;
                    }

                    const result = data && typeof data.result === 'object' ? data.result : {};
                    const ok = result.ok === true;

                    asiUpdateMessage(messageId, {
                        text: ok
                            ? `Utilizador ${result.username} desbloqueado em ${asiPfcgSystem}.`
                            : `Não foi possível desbloquear o utilizador em ${asiPfcgSystem}.`,
                        html: asiBuildUserUnlockResultHtml(result),
                        isProcessing: false,
                        wide: true
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                    asiUpdateComposerState();
                    setTimeout(() => {
                        asiPresentConfiguracoesMenu();
                    }, 400);
                    resolve();
                } catch (error) {
                    asiStopUserCreatePolling();
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível desbloquear o utilizador em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(`Não foi possível desbloquear o utilizador em ${asiPfcgSystem}.`, error.message || ''),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    resolve();
                } finally {
                    asiUserCreatePollingInFlight = false;
                }
            }, ASI_PFCG_POLL_INTERVAL_MS);
        });
    }

    async function asiStartUserUnlock(username) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }

        const processingMessage = asiCreateMessage('assistant', `A desbloquear ${username} em ${asiPfcgSystem} via RFC...`, {
            html: asiBuildPfcgGenericProcessingHtml(`A desbloquear ${username} em ${asiPfcgSystem} via RFC...`),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/user/unlock', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ username, system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }
            await asiPollUserUnlock(jobId, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível desbloquear ${username} em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível desbloquear ${username} em ${asiPfcgSystem}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    function asiBuildProjetoPerfilResultHtml(actionName, result, label) {
        asiEnsurePfcgResultStyles();
        if (!result) {
            return '<div class="asi-pfcg-result-card" style="max-width: 580px;"><p style="margin: 0; font-size: 0.82rem; color: #64748b;">Processo concluído sem dados adicionais.</p></div>';
        }

        if (actionName === 'departamento' && result.subacao === 'listar') {
            const deps = Array.isArray(result.departamentos) ? result.departamentos : [];
            if (!deps.length) {
                return '<div class="asi-pfcg-result-card" style="max-width: 480px; padding: 10px;"><p style="margin: 0; color: #64748b; font-size: 0.82rem;">Nenhum departamento encontrado na folha CONTROLO.</p></div>';
            }
            const items = deps.map(d => {
                const depName = escapeHtml(d.departamento || '');
                const status = escapeHtml(d.status || '');
                const isPending = d.pendente || status.toUpperCase() === 'PENDENTE';
                const statusBadge = status
                    ? (isPending
                        ? `<span title="${status}" style="display: inline-flex; align-items: center; justify-content: center; width: 16px; height: 16px; border-radius: 999px; background: #fef3c7; color: #b45309; font-size: 10px; font-weight: 800; flex-shrink: 0;">•</span>`
                        : `<span title="${status}" style="display: inline-flex; align-items: center; justify-content: center; width: 16px; height: 16px; border-radius: 999px; background: #dcfce7; color: #16a34a; font-size: 10.5px; font-weight: 800; flex-shrink: 0;">✓</span>`)
                    : '';
                return `
                    <label class="asi-depto-card" style="display: flex; align-items: center; justify-content: space-between; gap: 6px; padding: 7px 10px; background: #ffffff; border: 1px solid #e2e8f0; border-radius: 8px; cursor: pointer; transition: background 0.15s ease, border-color 0.15s ease, box-shadow 0.15s ease; min-width: 0; margin: 0; user-select: none;">
                        <input type="checkbox" class="asi-depto-cb" value="${depName}" onchange="asiSyncDeptoSelectionUI(this)" style="display: none;">
                        <span class="asi-depto-name" style="flex: 1; min-width: 0; display: block; font-weight: 600; color: #1e293b; font-size: 11.5px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;" title="${depName}">${depName}</span>
                        ${statusBadge}
                    </label>
                `;
            }).join('');

            const isSu53Mode = asiProjetoPerfilDeptoForSu53;
            const runBtnLabel = isSu53Mode ? 'Executar SU53' : 'Analisar selecionados';
            return `
                <div class="asi-pfcg-result-card asi-depto-selector-card" data-su53-mode="${isSu53Mode ? '1' : '0'}" style="width: 100%; max-width: 960px; display: flex; flex-direction: column; gap: 8px;">
                    <div style="display: flex; align-items: center; justify-content: space-between; gap: 10px; padding-bottom: 6px; border-bottom: 1px solid #e2e8f0;">
                        <div style="display: flex; align-items: center; gap: 8px;">
                            <span style="font-size: 12px; font-weight: 700; color: #1e293b;">Departamentos (${deps.length})</span>
                            <span class="asi-depto-selected-count" style="font-size: 11px; font-weight: 600; color: #64748b;">0 selecionados</span>
                        </div>
                        <div style="display: flex; align-items: center; gap: 6px;">
                            <button type="button" class="asi-depto-toggle-all" onclick="asiToggleAllDeptoCards(this)" style="padding: 4px 10px; font-size: 11px; font-weight: 600; color: #334155; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; cursor: pointer;">Selecionar tudo</button>
                            <button type="button" class="asi-depto-run-btn" onclick="asiRunSelectedDeptos(this)" disabled style="padding: 4px 12px; font-size: 11px; font-weight: 700; color: #ffffff; background: #2563eb; border: none; border-radius: 6px; cursor: not-allowed; opacity: 0.5;">${runBtnLabel}</button>
                        </div>
                    </div>
                    <div style="display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 6px;">
                        ${items}
                    </div>
                </div>
            `;
        }

        const isOk = result.ok !== false && result.status !== 'ERRO' && result.status !== 'FALHA';
        const pillClass = isOk ? 'asi-pfcg-result-pill--success' : 'asi-pfcg-result-pill--warning';
        const accent = isOk ? '#16a34a' : '#d97706';
        const statusText = escapeHtml(result.status || (isOk ? 'SUCESSO' : 'ATENÇÃO'));
        const message = escapeHtml(result.message || '');

        let detailsHtml = '';

        if (actionName === 'execucao') {
            const total = result.total_departamentos_processados || 0;
            const fila = Array.isArray(result.fila_processada) ? result.fila_processada : [];
            detailsHtml += `
                <div class="asi-pfcg-result-grid" style="grid-template-columns: repeat(2, minmax(0, 1fr)); column-gap: 12px; row-gap: 6px; margin-top: 2px;">
                    ${asiBuildPfcgResultField('Departamentos Processados', total)}
                </div>
            `;
            if (fila.length > 0) {
                detailsHtml += `<div style="margin-top: 6px; font-size: 0.75rem; color: var(--text-secondary);"><strong>Fila:</strong> ${escapeHtml(fila.join(', '))}</div>`;
            }
        } else if (actionName === 'departamento') {
            if (result.subacao === 'analisar') {
                const dep = escapeHtml(result.departamento || '');
                const totalUsers = result.total_usuarios !== undefined ? result.total_usuarios : (result.proposta ? result.proposta.total_utilizadores : 0);
                const totalCompostas = result.total_compostas !== undefined ? result.total_compostas : (result.proposta ? result.proposta.total_roles : 0);
                const totalSingles = result.total_singles || 0;
                detailsHtml += `
                    <div class="asi-pfcg-result-grid" style="grid-template-columns: repeat(3, minmax(0, 1fr)); column-gap: 12px; row-gap: 6px; margin-top: 2px;">
                        ${asiBuildPfcgResultField('Departamento', dep, 'asi-pfcg-result-value--nowrap')}
                        ${asiBuildPfcgResultField('Utilizadores', totalUsers)}
                        ${asiBuildPfcgResultField('Compostas', totalCompostas)}
                        ${totalSingles ? asiBuildPfcgResultField('Singles', totalSingles) : ''}
                    </div>
                `;
                const users = Array.isArray(result.usuarios) ? result.usuarios : [];
                if (users.length > 0) {
                    detailsHtml += `
                        <div style="margin-top: 8px;">
                            <div style="font-size: 0.72rem; font-weight: 700; text-transform: uppercase; color: var(--text-secondary); margin-bottom: 4px;">Utilizadores (${users.length}):</div>
                            <div style="max-height: 140px; overflow-y: auto; display: flex; flex-direction: column; gap: 3px; font-size: 0.78rem;">
                                ${users.map(u => `<div style="padding: 2px 6px; background: rgba(0,0,0,0.02); border-radius: 4px;"><strong>${escapeHtml(u.usuario || '')}</strong> - ${escapeHtml(u.nome || '')} <span style="color:#64748b;">(${escapeHtml(u.cargo || 'N/A')})</span></div>`).join('')}
                            </div>
                        </div>
                    `;
                }
            } else {
                detailsHtml += `<div class="asi-pfcg-result-grid" style="grid-template-columns: 1fr; margin-top: 2px;">${asiBuildPfcgResultField('Departamento', escapeHtml(result.departamento || ''))}</div>`;
            }
        } else if (actionName === 'utilizador') {
            const u = escapeHtml(result.username || '');
            const depto = escapeHtml(result.departamento || 'Não atribuído');
            const totalRoles = result.total_roles || (Array.isArray(result.roles) ? result.roles.length : 0);
            let statusPrdTxt = '';
            if (result.detalhes_prd) {
                const prd = result.detalhes_prd;
                statusPrdTxt = prd.existe ? (prd.bloqueado ? 'Bloqueado em PRD' : 'Ativo em PRD') : 'Inexistente em PRD';
            }
            detailsHtml += `
                <div class="asi-pfcg-result-grid" style="grid-template-columns: repeat(3, minmax(0, 1fr)); column-gap: 12px; row-gap: 6px; margin-top: 2px;">
                    ${asiBuildPfcgResultField('Utilizador', u, 'asi-pfcg-result-value--nowrap')}
                    ${asiBuildPfcgResultField('Departamento', depto)}
                    ${asiBuildPfcgResultField('Total Roles', totalRoles)}
                    ${statusPrdTxt ? asiBuildPfcgResultField('Estado PRD', statusPrdTxt) : ''}
                </div>
            `;
            if (Array.isArray(result.roles) && result.roles.length > 0) {
                detailsHtml += `
                    <div style="margin-top: 8px;">
                        <div style="font-size: 0.72rem; font-weight: 700; text-transform: uppercase; color: var(--text-secondary); margin-bottom: 4px;">Funções Atribuídas (${result.roles.length}):</div>
                        <div style="max-height: 140px; overflow-y: auto; display: flex; flex-direction: column; gap: 2px; font-size: 0.76rem;">
                            ${result.roles.map(r => `<div><code>${escapeHtml(typeof r === 'string' ? r : (r.role || JSON.stringify(r)))}</code></div>`).join('')}
                        </div>
                    </div>
                `;
            }
        } else if (actionName === 'pesquisa') {
            const tc = escapeHtml(result.tcode || '');
            const roles = Array.isArray(result.roles) ? result.roles : [];
            detailsHtml += `
                <div class="asi-pfcg-result-grid" style="grid-template-columns: repeat(2, minmax(0, 1fr)); column-gap: 12px; row-gap: 6px; margin-top: 2px;">
                    ${asiBuildPfcgResultField('Transação', tc, 'asi-pfcg-result-value--nowrap')}
                    ${asiBuildPfcgResultField('Funções Encontradas', roles.length)}
                </div>
            `;
            if (result.encontrado === false) {
                detailsHtml += '<div style="color: #dc2626; font-size: 0.78rem; margin-top: 4px;">Não foram encontradas funções no catálogo oficial para esta transação.</div>';
            } else if (roles.length > 0) {
                detailsHtml += `
                    <div style="margin-top: 6px;">
                        <div style="max-height: 140px; overflow-y: auto; display: flex; flex-direction: column; gap: 2px; font-size: 0.76rem;">
                            ${roles.map(r => `<div><code>${escapeHtml(r.role || r)}</code>${r.descricao ? ` <span style="color:#64748b;">- ${escapeHtml(r.descricao)}</span>` : ''}</div>`).join('')}
                        </div>
                    </div>
                `;
            }
            if (result.subacao === 'atribuir' && result.username) {
                const atribuicaoTxt = result.sucesso_atribuicao ? 'Sucesso' : 'Falha';
                detailsHtml += `<div style="margin-top: 6px; font-size: 0.78rem;"><strong>Atribuição a ${escapeHtml(result.username)}:</strong> <span style="color:${result.sucesso_atribuicao ? '#16a34a' : '#dc2626'}; font-weight: 700;">${atribuicaoTxt}</span></div>`;
            }
        } else if (actionName === 'corrigir') {
            const disc = result.total_discrepancias !== undefined ? result.total_discrepancias : 0;
            const deps = Array.isArray(result.departamentos_corrigidos) ? result.departamentos_corrigidos : [];
            detailsHtml += `
                <div class="asi-pfcg-result-grid" style="grid-template-columns: repeat(2, minmax(0, 1fr)); column-gap: 12px; row-gap: 6px; margin-top: 2px;">
                    ${asiBuildPfcgResultField('Discrepâncias', disc)}
                    ${deps.length > 0 ? asiBuildPfcgResultField('Departamentos', deps.join(', ')) : ''}
                </div>
            `;
        } else if (actionName === 'su53') {
            const isDeptoMode = result.modo === 'departamento';
            const u = escapeHtml(result.usuario || '');
            const depRaw = String(result.departamento || '');
            const env = String(result.target_env || 'PRD');
            const totalErros = result.total_erros_buffer !== undefined ? result.total_erros_buffer : (result.total_erros || 0);
            const transacoesList = Array.isArray(result.transacoes_bloqueadas) ? result.transacoes_bloqueadas : (Array.isArray(result.transacoes) ? result.transacoes : []);
            const objetosList = Array.isArray(result.objetos_em_falta) ? result.objetos_em_falta : (Array.isArray(result.objetos) ? result.objetos : []);

            if (isDeptoMode) {
                const totalUsers = result.total_usuarios || 0;
                const usersWithErr = result.total_usuarios_com_erros || 0;
                const resumo = Array.isArray(result.usuarios_resumo) ? result.usuarios_resumo : [];
                const usersErrList = resumo.filter(x => (x.total_erros || 0) > 0);
                const depShort = depRaw.replace(/\s*\(.*$/, '').trim() || depRaw;
                detailsHtml += `
                    <div class="asi-pfcg-result-grid" style="grid-template-columns: repeat(4, minmax(0, 1fr)); column-gap: 10px; row-gap: 6px; margin-top: 2px;">
                        ${asiBuildPfcgResultField('Departamento', depShort, 'asi-pfcg-result-value--nowrap')}
                        ${asiBuildPfcgResultField('Utilizadores', totalUsers)}
                        ${asiBuildPfcgResultField('Com Erros', usersWithErr)}
                        ${asiBuildPfcgResultField('Ambiente', env)}
                    </div>
                `;
                if (usersErrList.length > 0) {
                    detailsHtml += `
                        <div style="margin-top: 8px;">
                            <div style="font-size: 0.72rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; color: var(--text-secondary); margin-bottom: 6px;">
                                Utilizadores com Falhas SU53 (${usersErrList.length}) — clique num utilizador para tratar:
                            </div>
                            <div style="display: flex; flex-direction: column; gap: 6px;">
                                ${usersErrList.map(item => {
                                    const uid = String(item.usuario || '').trim().toUpperCase();
                                    const userTcodes = transacoesList.filter(t => String(t.usuario || '').trim().toUpperCase() === uid);
                                    const userObjs = objetosList.filter(o => String(o.usuario || '').trim().toUpperCase() === uid);
                                    const summaryLines = [];
                                    if (userTcodes.length > 0) {
                                        const tcTags = userTcodes.map(t => `<code style="background:rgba(239,68,68,0.08); color:#dc2626; padding:1px 5px; border-radius:4px; font-weight:700;">${escapeHtml(t.tcode || '')}</code>`).join(' ');
                                        summaryLines.push(`<div style="display:flex; flex-wrap:wrap; align-items:center; gap:4px; font-size:0.74rem; color:#475569;"><span style="color:#dc2626; font-weight:600;">Transações:</span> ${tcTags}</div>`);
                                    }
                                    userObjs.forEach(o => {
                                        const code = escapeHtml(o.objeto || '');
                                        const desc = escapeHtml(o.descricao || '');
                                        summaryLines.push(`<div style="font-size:0.74rem; color:#475569;">• <strong style="color:#b45309;">${code}</strong>${desc ? ` - ${desc}` : ''}</div>`);
                                    });
                                    return `
                                        <div data-agent-action-id="projeto-perfil-su53-user:${escapeHtml(uid)}" style="display: flex; flex-direction: column; gap: 4px; padding: 8px 10px; background: #ffffff; border: 1px solid #e2e8f0; border-radius: 8px; cursor: pointer; transition: background 0.15s ease, border-color 0.15s ease;" onmouseover="this.style.background='#f8fafc'; this.style.borderColor='#cbd5e1';" onmouseout="this.style.background='#ffffff'; this.style.borderColor='#e2e8f0';" title="Clique para abrir o diagnóstico completo e tratar ${escapeHtml(uid)}">
                                            <div style="display: flex; align-items: center; justify-content: space-between; gap: 8px; font-size: 0.8rem;">
                                                <span><strong>${escapeHtml(uid)}</strong>${item.nome ? ` <span style="color:#64748b;">— ${escapeHtml(item.nome)}</span>` : ''}</span>
                                                <span style="font-size: 0.72rem; font-weight: 700; color: #dc2626; white-space: nowrap;">${item.total_transacoes || 0} tcodes · ${item.total_objetos || 0} objetos</span>
                                            </div>
                                            ${summaryLines.length ? `<div style="display:flex; flex-direction:column; gap:2px; padding-left:4px;">${summaryLines.join('')}</div>` : ''}
                                        </div>
                                    `;
                                }).join('')}
                            </div>
                        </div>
                    `;
                }
            } else {
                detailsHtml += `
                    <div class="asi-pfcg-result-grid" style="grid-template-columns: repeat(3, minmax(0, 1fr)); column-gap: 12px; row-gap: 6px; margin-top: 2px;">
                        ${asiBuildPfcgResultField('Utilizador', result.usuario || '', 'asi-pfcg-result-value--nowrap')}
                        ${asiBuildPfcgResultField('Ambiente', env)}
                        ${asiBuildPfcgResultField('Erros no Buffer', totalErros)}
                    </div>
                `;
            }
            if (!isDeptoMode && transacoesList.length > 0) {
                detailsHtml += `
                    <div style="margin-top: 8px;">
                        <div style="font-size: 0.72rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; color: var(--text-secondary); margin-bottom: 4px;">
                            Transações Bloqueadas (${transacoesList.length}):
                        </div>
                        <div style="display: flex; flex-direction: column; gap: 4px;">
                            ${transacoesList.map(t => `
                                <div style="display: flex; align-items: center; justify-content: space-between; padding: 4px 8px; background: rgba(239, 68, 68, 0.06); border: 1px solid rgba(239, 68, 68, 0.18); border-radius: 6px; font-size: 0.8rem;">
                                    <span style="font-family: monospace; font-weight: 700; color: #dc2626;">${escapeHtml(t.tcode || '')} <span style="font-weight: 500; font-size: 0.74rem; color: #64748b;">(RC=${escapeHtml(String(t.rc || ''))})</span></span>
                                    ${t.sugestao_role ? `<span style="font-size: 0.74rem; color: #0284c7;">Sugestão: <code>${escapeHtml(t.sugestao_role)}</code></span>` : ''}
                                </div>
                            `).join('')}
                        </div>
                    </div>
                `;
            }
            if (!isDeptoMode && objetosList.length > 0) {
                detailsHtml += `
                    <div style="margin-top: 8px;">
                        <div style="font-size: 0.72rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; color: var(--text-secondary); margin-bottom: 4px;">
                            Objetos em Falta (${objetosList.length}):
                        </div>
                        <div style="display: flex; flex-direction: column; gap: 4px;">
                            ${objetosList.map(o => {
                                const aplicacao = escapeHtml(o.aplicacao || 'Não identificada');
                                const nomeAplicacao = escapeHtml(o.nome_aplicacao || 'Descrição não encontrada');
                                const objNome = escapeHtml(o.objeto || '');
                                const objDesc = escapeHtml(o.descricao || '');
                                const dataHora = escapeHtml(o.data_hora || '');
                                const funcoesProposta = Array.isArray(o.funcoes_proposta) ? o.funcoes_proposta : [];
                                const rcTxt = o.rc !== undefined ? ` (RC=${escapeHtml(String(o.rc))})` : '';
                                let camposContent = '';
                                if (o.campos_formatados) {
                                    camposContent = escapeHtml(o.campos_formatados);
                                } else if (Array.isArray(o.campos) && o.campos.length > 0) {
                                    camposContent = escapeHtml(o.campos.map(c => `${c.campo || ''} = ${c.valor || ''}`).join(', '));
                                }
                                return `
                                    <div style="padding: 5px 8px; background: rgba(245, 158, 11, 0.06); border: 1px solid rgba(245, 158, 11, 0.2); border-radius: 6px; font-size: 0.8rem;">
                                        <div style="font-weight: 700; color: #0f172a; margin-bottom: 4px;">Aplicação: <code>${aplicacao}</code> - ${nomeAplicacao}</div>
                                        <div style="display: flex; align-items: center; justify-content: space-between; font-weight: 700; color: #b45309;">
                                            <span>${objNome}${objDesc ? ` <span style="font-weight: 500; font-size: 0.74rem; color: #64748b;">- ${objDesc}</span>` : ''}</span>
                                            ${rcTxt ? `<span style="font-size: 0.72rem; color: #64748b;">${rcTxt}</span>` : ''}
                                        </div>
                                        ${camposContent ? `<div style="font-size: 0.75rem; color: #475569; margin-top: 2px;">• <strong>Campo:</strong> <code style="font-size: 0.75rem; background: rgba(0,0,0,0.04); padding: 1px 4px; border-radius: 4px;">${camposContent}</code></div>` : ''}
                                        ${dataHora ? `<div style="font-size: 0.75rem; color: #475569; margin-top: 2px;">• <strong>Horário:</strong> ${dataHora}</div>` : ''}
                                        <div style="font-size: 0.75rem; color: #475569; margin-top: 4px;"><strong>Função na Proposta:</strong></div>
                                        ${funcoesProposta.length > 0 ? funcoesProposta.map(f => `
                                            <div style="font-size: 0.75rem; color: #0f766e; margin-top: 2px;">
                                                <code>${escapeHtml(f.role || '')}</code>${f.descricao ? ` - ${escapeHtml(f.descricao)}` : ''}
                                                ${f.linha_funcao && f.linha_transacao ? `<span style="color: #64748b;"> (função: linha ${escapeHtml(String(f.linha_funcao))}; transação: linha ${escapeHtml(String(f.linha_transacao))})</span>` : ''}
                                            </div>
                                        `).join('') : '<div style="font-size: 0.75rem; color: #b45309;">Não encontrada na sheet Proposta</div>'}
                                    </div>
                                `;
                            }).join('')}
                        </div>
                    </div>
                `;
            }
        } else if (actionName === 'atribuir_su53') {
            const u = escapeHtml(result.usuario || '');
            const comp = escapeHtml(result.composite_role || '');
            const env = escapeHtml(result.target_env || 'PRD');
            const funcs = Array.isArray(result.funcoes_atribuidas) ? result.funcoes_atribuidas : [];
            const objs = Array.isArray(result.objetos_atribuidos) ? result.objetos_atribuidos : [];

            detailsHtml += `
                <div class="asi-pfcg-result-grid" style="grid-template-columns: repeat(3, minmax(0, 1fr)); column-gap: 12px; row-gap: 6px; margin-top: 2px;">
                    ${asiBuildPfcgResultField('Utilizador', u, 'asi-pfcg-result-value--nowrap')}
                    ${asiBuildPfcgResultField('Função Composta', comp, 'asi-pfcg-result-value--nowrap')}
                    ${asiBuildPfcgResultField('Ambiente', env)}
                </div>
            `;

            if (funcs.length > 0) {
                detailsHtml += `
                    <div style="margin-top: 8px;">
                        <div style="font-size: 0.72rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; color: var(--text-secondary); margin-bottom: 4px;">
                            Funções Atribuídas à Composta (${funcs.length}):
                        </div>
                        <div style="display: flex; flex-direction: column; gap: 4px;">
                            ${funcs.map(f => `
                                <div style="display: flex; align-items: center; justify-content: space-between; padding: 4px 8px; background: rgba(34, 197, 94, 0.06); border: 1px solid rgba(34, 197, 94, 0.2); border-radius: 6px; font-size: 0.8rem;">
                                    <span><strong>${escapeHtml(f.tcode || '')}</strong> &rarr; <code>${escapeHtml(f.role || '')}</code></span>
                                    <span style="font-size: 0.72rem; color: #16a34a; font-weight: 700;">✓ Atribuída & Ajustada</span>
                                </div>
                            `).join('')}
                        </div>
                    </div>
                `;
            }

            if (objs.length > 0) {
                detailsHtml += `
                    <div style="margin-top: 8px;">
                        <div style="font-size: 0.72rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; color: var(--text-secondary); margin-bottom: 4px;">
                            Objetos Registados em PFCG_AUTHORITY (${objs.length}):
                        </div>
                        <div style="display: flex; flex-direction: column; gap: 4px;">
                            ${objs.map(o => `
                                <div style="padding: 5px 8px; background: rgba(59, 130, 246, 0.06); border: 1px solid rgba(59, 130, 246, 0.2); border-radius: 6px; font-size: 0.8rem;">
                                    <div style="display: flex; align-items: center; justify-content: space-between; font-weight: 700; color: #1d4ed8;">
                                        <span>${escapeHtml(o.objeto || '')} &bull; Perfil: <code>${escapeHtml(o.role || '')}</code></span>
                                        <span style="font-size: 0.72rem; color: #16a34a;">✓ ${escapeHtml(o.status || 'REGISTADO')}</span>
                                    </div>
                                    ${o.actvt ? `<div style="font-size: 0.75rem; color: #475569; margin-top: 2px;">• <strong>Campo:</strong> <code>ACTVT = ${escapeHtml(o.actvt)}</code></div>` : ''}
                                </div>
                            `).join('')}
                        </div>
                    </div>
                `;
            }
        }

        const isCompactSu53Depto = actionName === 'su53' && result.modo === 'departamento';
        const headingText = isCompactSu53Depto ? 'Diagnóstico SU53' : label;
        const noteBlock = (!isCompactSu53Depto && message)
            ? `<div class="asi-pfcg-result-note" style="margin-top: 4px; margin-bottom: 6px; font-size: 0.80rem; color: var(--text-secondary); line-height: 1.35;">${message}</div>`
            : '';

        return `
            <div class="asi-pfcg-result-card" style="max-width: 580px; width: 100%;">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${accent}; font-size: 0.88rem;">${escapeHtml(headingText)}</div>
                    <span class="asi-pfcg-result-pill ${pillClass}">${statusText}</span>
                </div>
                ${noteBlock}
                <div class="asi-pfcg-result-shell" style="margin-top: 6px; padding-top: 6px;">
                    ${detailsHtml}
                </div>
            </div>
        `;
    }

    window.asiSyncDeptoSelectionUI = function(el) {
        const card = el && el.closest ? el.closest('.asi-depto-selector-card') : null;
        if (!card) return;
        const cbs = Array.from(card.querySelectorAll('.asi-depto-cb'));
        const checked = cbs.filter(cb => cb.checked);
        cbs.forEach(cb => {
            const lbl = cb.closest('.asi-depto-card');
            if (!lbl) return;
            lbl.style.background = cb.checked ? '#eff6ff' : '#ffffff';
            lbl.style.borderColor = cb.checked ? '#2563eb' : '#e2e8f0';
            lbl.style.boxShadow = cb.checked ? '0 0 0 1px rgba(37, 99, 235, 0.25)' : 'none';
            const nameEl = lbl.querySelector('.asi-depto-name');
            if (nameEl) nameEl.style.color = cb.checked ? '#1d4ed8' : '#1e293b';
        });
        const countEl = card.querySelector('.asi-depto-selected-count');
        if (countEl) countEl.textContent = `${checked.length} selecionado${checked.length === 1 ? '' : 's'}`;
        const toggleBtn = card.querySelector('.asi-depto-toggle-all');
        if (toggleBtn) toggleBtn.textContent = (cbs.length > 0 && checked.length === cbs.length) ? 'Desselecionar tudo' : 'Selecionar tudo';
        const runBtn = card.querySelector('.asi-depto-run-btn');
        if (runBtn) {
            const isSu53 = card.dataset.su53Mode === '1';
            const baseLabel = isSu53 ? 'Executar SU53' : 'Analisar selecionados';
            runBtn.textContent = checked.length > 0 ? `${baseLabel} (${checked.length})` : baseLabel;
            runBtn.disabled = checked.length === 0;
            runBtn.style.opacity = checked.length === 0 ? '0.5' : '1';
            runBtn.style.cursor = checked.length === 0 ? 'not-allowed' : 'pointer';
        }
    };

    window.asiToggleAllDeptoCards = function(btn) {
        const card = btn && btn.closest ? btn.closest('.asi-depto-selector-card') : null;
        if (!card) return;
        const cbs = Array.from(card.querySelectorAll('.asi-depto-cb'));
        const allChecked = cbs.length > 0 && cbs.every(cb => cb.checked);
        cbs.forEach(cb => { cb.checked = !allChecked; });
        window.asiSyncDeptoSelectionUI(btn);
    };

    window.asiRunSelectedDeptos = async function(btn) {
        const card = btn && btn.closest ? btn.closest('.asi-depto-selector-card') : null;
        if (!card) return;
        const selected = Array.from(card.querySelectorAll('.asi-depto-cb:checked')).map(cb => cb.value.trim()).filter(Boolean);
        if (!selected.length) return;
        const isSu53 = card.dataset.su53Mode === '1';
        const joined = selected.join(',');
        const labelText = selected.length === 1 ? selected[0] : `${selected.length} departamentos (${selected.slice(0, 3).join(', ')}${selected.length > 3 ? '...' : ''})`;
        asiAppendMessage(asiCreateMessage('user', labelText));
        if (isSu53) {
            asiProjetoPerfilDeptoForSu53 = false;
            await asiStartProjetoPerfilJob('su53', `Diagnóstico SU53 (${asiProjetoPerfilSu53Env}) — ${labelText}`, { departamento: joined, environment: asiProjetoPerfilSu53Env });
        } else {
            await asiStartProjetoPerfilJob('departamento', `Análise de Departamento: ${selected[0]}`, { departamento: selected[0], subacao: 'analisar' });
        }
    };

    let asiProjetoPerfilPollingTimer = null;
    let asiProjetoPerfilPollingInFlight = false;

    function asiStopProjetoPerfilPolling() {
        if (asiProjetoPerfilPollingTimer) {
            clearInterval(asiProjetoPerfilPollingTimer);
            asiProjetoPerfilPollingTimer = null;
        }
        asiProjetoPerfilPollingInFlight = false;
    }

    async function asiPollProjetoPerfilJob(actionName, jobId, messageId, label) {
        const startedAt = Date.now();
        asiStopProjetoPerfilPolling();

        return new Promise((resolve) => {
            asiProjetoPerfilPollingTimer = setInterval(async () => {
                if (asiProjetoPerfilPollingInFlight) return;
                if ((Date.now() - startedAt) >= 300000) {
                    asiStopProjetoPerfilPolling();
                    asiUpdateMessage(messageId, {
                        text: `O processo ${label} está a demorar mais do que o esperado.`,
                        html: asiBuildPfcgErrorHtml(
                            `O processo ${label} está a demorar mais do que o esperado.`,
                            'Verifique se o worker Windows está ativo antes de repetir a operação.'
                        ),
                        isProcessing: false,
                        isThinkingOnly: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    resolve();
                    return;
                }

                asiProjetoPerfilPollingInFlight = true;
                try {
                    const response = await fetch(`/api/salsa-it-agent/projeto-perfil/${encodeURIComponent(actionName)}/${encodeURIComponent(jobId)}`, {
                        method: 'GET',
                        headers: { 'Accept': 'application/json' }
                    });
                    const data = await response.json().catch(() => ({}));
                    if (!response.ok) {
                        throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                    }

                    if (data.state === 'pending' || data.state === 'running') {
                        const elapsed = Date.now() - startedAt;
                        const activeIdx = data.state === 'pending' ? 0 : (elapsed > 7000 ? 2 : 1);
                        asiUpdateMessage(messageId, {
                            processingSteps: asiGetStepsForAction(actionName, label, activeIdx),
                            isThinkingOnly: true,
                            isProcessing: true
                        });
                        return;
                    }

                    asiStopProjetoPerfilPolling();

                    if (data.state === 'failed') {
                        asiUpdateMessage(messageId, {
                            text: `Erro ao executar ${label}.`,
                            html: asiBuildPfcgErrorHtml(`Erro ao executar ${label}.`, data.message || ''),
                            isProcessing: false,
                            isThinkingOnly: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false };
                        asiUpdateComposerState();
                        resolve();
                        return;
                    }

                    const result = data.result || {};
                    const resultHtml = asiBuildProjetoPerfilResultHtml(actionName, result, label);

                    const followActions = [];
                    if (actionName === 'su53' && result.modo !== 'departamento') {
                        const tcCount = Array.isArray(result.transacoes_bloqueadas) ? result.transacoes_bloqueadas.length : 0;
                        const objCount = Array.isArray(result.objetos_em_falta) ? result.objetos_em_falta.length : 0;
                        const targetUser = result.usuario || '';
                        if (tcCount > 0) {
                            followActions.push({
                                id: `projeto-perfil-atribuir-su53:${targetUser}:transacoes`,
                                label: `Atribuir Transações (${tcCount})`,
                                icon: 'lightning'
                            });
                        }
                        if (objCount > 0) {
                            followActions.push({
                                id: `projeto-perfil-atribuir-su53:${targetUser}:objetos`,
                                label: `Atribuir Objetos (${objCount})`,
                                icon: 'shield'
                            });
                        }
                        if (tcCount > 0 && objCount > 0) {
                            followActions.push({
                                id: `projeto-perfil-atribuir-su53:${targetUser}:ambos`,
                                label: 'Atribuir Tudo',
                                icon: 'check'
                            });
                        }
                    }

                    followActions.push(
                        {
                            id: 'projeto-perfil-autorizacao',
                            label: 'Voltar ao Projeto Perfil',
                            icon: 'authorization',
                            prompt: 'Quero voltar ao menu Projeto Perfil de Autorização.',
                            followupText: 'Escolha uma opção de Projeto Perfil de Autorização:',
                            followupActionsSource: 'children'
                        },
                        { ...ASI_MAIN_MENU_ACTION, prompt: 'Quero voltar ao menu principal.' }
                    );

                    let messageText = result.message || `Processo ${label} concluído.`;
                    if (actionName === 'departamento' && result.subacao === 'listar') {
                        messageText = '';
                    }

                    asiUpdateMessage(messageId, {
                        text: messageText,
                        html: resultHtml,
                        isProcessing: false,
                        isThinkingOnly: false,
                        wide: actionName === 'departamento' && result.subacao === 'listar',
                        actions: followActions,
                        actionLevel: 1
                    });

                    asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                    asiUpdateComposerState();

                    if (actionName === 'departamento' && result.subacao === 'listar') {
                        const isSu53Depto = asiProjetoPerfilDeptoForSu53;
                        setTimeout(() => {
                            asiAppendMessage(asiCreateMessage('assistant', isSu53Depto
                                ? 'Qual o departamento para diagnóstico SU53? (Pode clicar numa opção acima ou escrever o nome do departamento):'
                                : 'Qual o departamento que quer processar? (Pode clicar numa opção acima ou escrever o nome do departamento):'));
                            asiConversationState = {
                                ...asiConversationState,
                                awaitingInput: isSu53Depto ? ASI_PROJETO_PERFIL_SU53_DEPTO_INPUT : ASI_PROJETO_PERFIL_DEPTO_INPUT,
                                isBusy: false
                            };
                            asiUpdateComposerState();
                            const { input } = asiGetElements();
                            if (input) input.focus();
                        }, 200);
                    }

                    resolve();
                } catch (error) {
                    asiStopProjetoPerfilPolling();
                    asiUpdateMessage(messageId, {
                        text: `Erro ao consultar estado de ${label}.`,
                        html: asiBuildPfcgErrorHtml(`Erro ao consultar estado de ${label}.`, error.message || ''),
                        isProcessing: false,
                        isThinkingOnly: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    resolve();
                } finally {
                    asiProjetoPerfilPollingInFlight = false;
                }
            }, 1000);
        });
    }

    async function asiStartProjetoPerfilJob(actionName, label, payload = {}) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }

        const processingMessage = asiCreateMessage('assistant', '', {
            isThinkingOnly: true,
            isProcessing: true,
            processingSteps: asiGetStepsForAction(actionName, label, 0)
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch(`/api/salsa-it-agent/projeto-perfil/${encodeURIComponent(actionName)}`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify(payload)
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }
            await asiPollProjetoPerfilJob(actionName, jobId, processingMessage.id, label);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível iniciar ${label}.`,
                html: asiBuildPfcgErrorHtml(`Não foi possível iniciar ${label}.`, error.message || ''),
                isProcessing: false,
                isThinkingOnly: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    let asiConfigSu53PollingTimer = null;
    let asiConfigSu53PollingInFlight = false;

    function asiStopConfigSu53Polling() {
        if (asiConfigSu53PollingTimer) {
            clearInterval(asiConfigSu53PollingTimer);
            asiConfigSu53PollingTimer = null;
        }
        asiConfigSu53PollingInFlight = false;
    }

    function asiBuildConfigSu53ResultHtml(result, label) {
        asiEnsurePfcgResultStyles();
        if (!result) {
            return '<div class="asi-pfcg-result-card" style="max-width: 600px;"><p style="margin: 0; font-size: 0.82rem; color: #64748b;">Consulta concluída sem dados.</p></div>';
        }
        const isOk = result.ok !== false && result.status !== 'ERRO';
        const pillClass = isOk ? 'asi-pfcg-result-pill--success' : 'asi-pfcg-result-pill--warning';
        const accent = isOk ? '#16a34a' : '#d97706';
        const statusText = escapeHtml(result.status || (isOk ? 'SUCESSO' : 'ATENÇÃO'));
        const u = escapeHtml(result.usuario || '*');
        const env = escapeHtml(result.target_env || asiConfigSu53Env || 'PRD');
        const totalErros = result.total_erros_buffer !== undefined ? result.total_erros_buffer : (result.total_erros || 0);
        const userSap = result.utilizador_sap || null;
        const nomeUser = escapeHtml(result.nome_utilizador || (userSap && userSap.nome) || '');
        const deptoSap = escapeHtml((userSap && userSap.departamento) || '');
        let estadoSap = 'N/A';
        if (userSap) {
            estadoSap = userSap.existe ? (userSap.bloqueado ? 'Bloqueado' : 'Ativo') : 'Não existe';
        }
        const totalRoles = result.total_roles_utilizador !== undefined ? result.total_roles_utilizador : 0;
        const transacoesList = Array.isArray(result.transacoes_bloqueadas) ? result.transacoes_bloqueadas : [];
        const objetosList = Array.isArray(result.objetos_em_falta) ? result.objetos_em_falta : [];
        const headingFull = nomeUser ? `${label} — ${nomeUser}` : label;

        let detailsHtml = `
            <div class="asi-pfcg-result-grid" style="grid-template-columns: repeat(4, minmax(0, 1fr)); column-gap: 10px; row-gap: 6px; margin-top: 2px;">
                ${asiBuildPfcgResultField('Utilizador', u, 'asi-pfcg-result-value--nowrap')}
                ${asiBuildPfcgResultField('Ambiente', env)}
                ${asiBuildPfcgResultField('Estado SAP', estadoSap)}
                ${asiBuildPfcgResultField('Erros Buffer', totalErros)}
            </div>
        `;

        if (nomeUser || deptoSap) {
            detailsHtml += `<div style="margin-top: 6px; font-size: 0.78rem; color: #1e293b;"><strong>Nome:</strong> ${nomeUser || '—'}${deptoSap ? ` <span style="color:#64748b;">(${deptoSap})</span>` : ''}</div>`;
        }

        if (u !== '*' && totalRoles > 0) {
            detailsHtml += `<div style="margin-top: 5px; font-size: 0.74rem; color: #475569;"><strong>Roles atribuídas no SAP (${env}):</strong> ${totalRoles}</div>`;
        }

        if (transacoesList.length > 0) {
            detailsHtml += `
                <div style="margin-top: 8px;">
                    <div style="font-size: 0.72rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; color: var(--text-secondary); margin-bottom: 4px;">
                        Transações Bloqueadas (${transacoesList.length}):
                    </div>
                    <div style="display: flex; flex-direction: column; gap: 5px;">
                        ${transacoesList.map(t => {
                            const rolesSap = Array.isArray(t.roles_sap) ? t.roles_sap : [];
                            const rolesHtml = rolesSap.length > 0
                                ? `<div style="margin-top: 3px; font-size: 0.73rem; color: #0369a1;"><strong>Roles no SAP (AGR_TCODES):</strong> ${rolesSap.map(r => `<code style="background:rgba(2,132,199,0.08); padding:1px 4px; border-radius:4px;">${escapeHtml(r.role || '')}</code>${r.utilizador_possui ? ' <span style="color:#16a34a; font-weight:700;">(já possui)</span>' : ''}`).join(', ')}</div>`
                                : `<div style="margin-top: 3px; font-size: 0.72rem; color: #64748b;">Nenhuma role encontrada em AGR_TCODES (${env}).</div>`;
                            return `
                                <div style="padding: 6px 8px; background: rgba(239, 68, 68, 0.05); border: 1px solid rgba(239, 68, 68, 0.18); border-radius: 6px; font-size: 0.8rem;">
                                    <div style="display: flex; align-items: center; justify-content: space-between; gap: 8px;">
                                        <span style="font-family: monospace; font-weight: 700; color: #dc2626;">${escapeHtml(t.tcode || '')}${t.descricao ? ` <span style="font-family: inherit; font-weight: 500; color: #475569;">- ${escapeHtml(t.descricao)}</span>` : ''}</span>
                                        <span style="font-size: 0.72rem; color: #64748b; white-space: nowrap;">(RC=${escapeHtml(String(t.rc || ''))})</span>
                                    </div>
                                    ${rolesHtml}
                                </div>
                            `;
                        }).join('')}
                    </div>
                </div>
            `;
        }

        if (objetosList.length > 0) {
            detailsHtml += `
                <div style="margin-top: 8px;">
                    <div style="font-size: 0.72rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; color: var(--text-secondary); margin-bottom: 4px;">
                        Objetos em Falta (${objetosList.length}):
                    </div>
                    <div style="display: flex; flex-direction: column; gap: 6px;">
                        ${objetosList.map(o => {
                            const rolesSap = Array.isArray(o.roles_sap) ? o.roles_sap : [];
                            const secWarn = o.proibido_seguranca
                                ? `<div style="margin-top: 3px; font-size: 0.72rem; color: #dc2626; font-weight: 700;">⚠ Objeto sensível/crítico — revisão manual na PFCG.</div>`
                                : '';
                            const rolesHtml = rolesSap.length > 0
                                ? `<div style="margin-top: 3px; font-size: 0.73rem; color: #0369a1;"><strong>Roles SAP com ${escapeHtml(o.aplicacao || '')}:</strong> ${rolesSap.slice(0, 5).map(r => `<code style="background:rgba(2,132,199,0.08); padding:1px 4px; border-radius:4px;">${escapeHtml(r.role || '')}</code>${r.utilizador_possui ? ' <span style="color:#16a34a; font-weight:700;">(possui)</span>' : ''}`).join(', ')}</div>`
                                : '';
                            return `
                                <div style="padding: 7px 9px; background: rgba(245, 158, 11, 0.06); border: 1px solid rgba(245, 158, 11, 0.22); border-radius: 6px; font-size: 0.78rem;">
                                    ${o.aplicacao ? `<div style="font-size: 0.75rem; font-weight: 700; color: #1e293b; margin-bottom: 2px;">Aplicação: ${escapeHtml(o.aplicacao)}${o.nome_aplicacao ? ` - ${escapeHtml(o.nome_aplicacao)}` : ''}</div>` : ''}
                                    <div style="display: flex; align-items: center; justify-content: space-between; gap: 8px;">
                                        <span><strong style="color: #b45309;">${escapeHtml(o.objeto || '')}</strong>${o.descricao ? ` <span style="color:#475569;">- ${escapeHtml(o.descricao)}</span>` : ''}</span>
                                        <span style="font-size: 0.72rem; color: #64748b;">(RC=${escapeHtml(String(o.rc || ''))})</span>
                                    </div>
                                    ${o.campos_formatados ? `<div style="font-size: 0.73rem; color: #475569; margin-top: 2px;">• <strong>Campos:</strong> <code>${escapeHtml(o.campos_formatados)}</code></div>` : ''}
                                    ${o.data_hora ? `<div style="font-size: 0.72rem; color: #64748b; margin-top: 1px;">• Horário: ${escapeHtml(o.data_hora)}</div>` : ''}
                                    ${secWarn}
                                    ${rolesHtml}
                                </div>
                            `;
                        }).join('')}
                    </div>
                </div>
            `;
        }

        if (transacoesList.length === 0 && objetosList.length === 0) {
            detailsHtml += `<div style="margin-top: 8px; padding: 8px 10px; background: rgba(34, 197, 94, 0.06); border: 1px solid rgba(34, 197, 94, 0.2); border-radius: 6px; font-size: 0.8rem; color: #15803d;">✓ Nenhum erro de autorização SU53 encontrado para <strong>${u}</strong> em <strong>${env}</strong>.</div>`;
        }

        return `
            <div class="asi-pfcg-result-card" style="max-width: 600px; width: 100%;">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${accent}; font-size: 0.88rem;">${escapeHtml(headingFull)}</div>
                    <span class="asi-pfcg-result-pill ${pillClass}">${statusText}</span>
                </div>
                <div class="asi-pfcg-result-shell" style="margin-top: 6px; padding-top: 6px;">
                    ${detailsHtml}
                </div>
            </div>
        `;
    }

    async function asiPollConfigSu53Job(jobId, messageId, label) {
        const startedAt = Date.now();
        asiStopConfigSu53Polling();

        return new Promise((resolve) => {
            asiConfigSu53PollingTimer = setInterval(async () => {
                if (asiConfigSu53PollingInFlight) return;
                if ((Date.now() - startedAt) >= 120000) {
                    asiStopConfigSu53Polling();
                    asiUpdateMessage(messageId, {
                        text: `O processo ${label} está a demorar mais do que o esperado.`,
                        html: asiBuildPfcgErrorHtml(`O processo ${label} excedeu o tempo limite.`, 'Verifique se o worker Windows está ativo.'),
                        isProcessing: false,
                        isThinkingOnly: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    resolve();
                    return;
                }

                asiConfigSu53PollingInFlight = true;
                try {
                    const response = await fetch(`/api/salsa-it-agent/config-su53/${encodeURIComponent(jobId)}`, {
                        headers: { Accept: 'application/json' }
                    });
                    const data = await response.json().catch(() => ({}));
                    if (!response.ok) {
                        throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                    }
                    const state = String(data.state || 'pending').toLowerCase();
                    if (state === 'pending' || state === 'running') {
                        const elapsedSec = (Date.now() - startedAt) / 1000;
                        const activeIdx = state === 'pending' ? 0 : Math.min(3, 1 + Math.floor(elapsedSec / 3));
                        asiUpdateMessage(messageId, {
                            processingSteps: [
                                { text: 'Validar ligação RFC ao SAP', state: activeIdx > 0 ? 'done' : 'active' },
                                { text: 'Consultar buffer SU53 no SAP', state: activeIdx > 1 ? 'done' : (activeIdx === 1 ? 'active' : 'pending') },
                                { text: 'Consultar USR02 / AGR_USERS / AGR_TCODES', state: activeIdx > 2 ? 'done' : (activeIdx === 2 ? 'active' : 'pending') },
                                { text: 'Preparar diagnóstico SAP', state: activeIdx === 3 ? 'active' : 'pending' }
                            ]
                        });
                        return;
                    }

                    asiStopConfigSu53Polling();
                    if (state !== 'succeeded') {
                        asiUpdateMessage(messageId, {
                            text: `Erro ao executar ${label}.`,
                            html: asiBuildPfcgErrorHtml(`Erro ao executar ${label}.`, data.message || ''),
                            isProcessing: false,
                            isThinkingOnly: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false };
                        asiUpdateComposerState();
                        resolve();
                        return;
                    }

                    const result = data.result || {};
                    const resultHtml = asiBuildConfigSu53ResultHtml(result, label);
                    asiUpdateMessage(messageId, {
                        text: result.message || `Diagnóstico ${label} concluído.`,
                        html: resultHtml,
                        isProcessing: false,
                        isThinkingOnly: false,
                        actions: [
                            { id: 'config-su53-nova', label: 'Nova Consulta SU53', icon: 'shield' },
                            { id: 'config-su53-voltar', label: 'Voltar às Configurações', icon: 'settings' },
                            { ...ASI_MAIN_MENU_ACTION, prompt: 'Quero voltar ao menu principal.' }
                        ],
                        actionLevel: 1
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                    asiUpdateComposerState();
                    resolve();
                } catch (error) {
                    asiStopConfigSu53Polling();
                    asiUpdateMessage(messageId, {
                        text: `Erro ao consultar estado de ${label}.`,
                        html: asiBuildPfcgErrorHtml(`Erro ao consultar estado de ${label}.`, error.message || ''),
                        isProcessing: false,
                        isThinkingOnly: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    resolve();
                } finally {
                    asiConfigSu53PollingInFlight = false;
                }
            }, 1000);
        });
    }

    async function asiStartConfigSu53Job(username, environment) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
        const uClean = String(username || '*').trim().toUpperCase() || '*';
        const envClean = ['PRD', 'QAD', 'DEV'].includes(String(environment || 'PRD').trim().toUpperCase())
            ? String(environment || 'PRD').trim().toUpperCase()
            : 'PRD';
        const label = `Diagnóstico SU53 SAP (${envClean}): ${uClean}`;

        const processingMessage = asiCreateMessage('assistant', '', {
            breadcrumb: ['Configurações', 'SU53', envClean],
            isThinkingOnly: true,
            isProcessing: true,
            processingSteps: [
                { text: 'Validar ligação RFC ao SAP', state: 'active' },
                { text: 'Consultar buffer SU53 no SAP', state: 'pending' },
                { text: 'Consultar USR02 / AGR_USERS / AGR_TCODES', state: 'pending' },
                { text: 'Preparar diagnóstico SAP', state: 'pending' }
            ]
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/config-su53', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ username: uClean, environment: envClean })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }
            await asiPollConfigSu53Job(jobId, processingMessage.id, label);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível iniciar ${label}.`,
                html: asiBuildPfcgErrorHtml(`Não foi possível iniciar ${label}.`, error.message || ''),
                isProcessing: false,
                isThinkingOnly: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
        }
    }

    async function asiStartUserCreateHrLookup(pernr) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();

        const processingMessage = asiCreateMessage('assistant', `A consultar dados de RH (PRD) para o PERNR ${pernr}...`, {
            html: asiBuildPfcgGenericProcessingHtml(`A consultar dados de RH (PRD) para o PERNR ${pernr}...`),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = {
            ...asiConversationState,
            userCreatePernr: pernr,
            userCreateMessageId: processingMessage.id,
            isBusy: true
        };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/user/create/hr-lookup', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({ pernr })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            asiConversationState = { ...asiConversationState, isBusy: true };
            asiUpdateComposerState();
            await asiPollUserCreateHrLookup(jobId, processingMessage.id, pernr);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: 'Não foi possível consultar os dados de RH.',
                html: asiBuildPfcgErrorHtml('Não foi possível consultar os dados de RH.', error.message || ''),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: ASI_USER_CREATE_PERNR_INPUT };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    async function asiPollUserCreateHrLookup(jobId, messageId, pernr) {
        const startedAt = Date.now();
        const { input } = asiGetElements();

        asiStopUserCreatePolling();
        return new Promise((resolve) => {
            asiUserCreatePollingTimer = setInterval(async () => {
                if (asiUserCreatePollingInFlight) return;
                if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                    asiStopUserCreatePolling();
                    asiUpdateMessage(messageId, {
                        text: 'A consulta de RH está a demorar mais do que o esperado.',
                        html: asiBuildPfcgErrorHtml(
                            'A consulta de RH está a demorar mais do que o esperado.',
                            'Verifique se o worker Windows está ativo e tente novamente.'
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: ASI_USER_CREATE_PERNR_INPUT };
                    asiUpdateComposerState();
                    resolve();
                    return;
                }

                asiUserCreatePollingInFlight = true;
                try {
                    const response = await fetch(`/api/salsa-it-agent/user/create/hr-lookup/${encodeURIComponent(jobId)}`, {
                        method: 'GET',
                        headers: { 'Accept': 'application/json' }
                    });
                    const data = await response.json().catch(() => ({}));

                    if (!response.ok) {
                        throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                    }

                    if (data.state === 'pending' || data.state === 'running') {
                        return;
                    }

                    asiStopUserCreatePolling();

                    if (data.state === 'failed') {
                        asiUpdateMessage(messageId, {
                            text: 'Não foi possível concluir a consulta de RH.',
                            html: asiBuildPfcgErrorHtml('Não foi possível concluir a consulta de RH.', data.message || ''),
                            isProcessing: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: ASI_USER_CREATE_PERNR_INPUT };
                        asiUpdateComposerState();
                        resolve();
                        return;
                    }

                    const result = data.result || {};
                    if (!result.ok) {
                        asiUpdateMessage(messageId, {
                            text: `Colaborador ${pernr} não encontrado nos dados de RH.`,
                            html: asiBuildPfcgErrorHtml(
                                `Colaborador ${pernr} não encontrado nos dados de RH (PRD).`,
                                result.message || ''
                            ),
                            isProcessing: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: ASI_USER_CREATE_PERNR_INPUT };
                        asiUpdateComposerState();
                        if (input) input.focus();
                        resolve();
                        return;
                    }

                    asiUpdateMessage(messageId, {
                        text: `Dados de RH encontrados: ${result.first_name} ${result.last_name} (${result.username}).`,
                        html: '',
                        isProcessing: false
                    });
                    asiConversationState = {
                        ...asiConversationState,
                        userCreateUsername: String(result.username || '').trim(),
                        userCreateFirstName: String(result.first_name || '').trim(),
                        userCreateLastName: String(result.last_name || '').trim(),
                        userCreateEmail: String(result.email || '').trim(),
                        awaitingInput: '',
                        isBusy: false
                    };
                    asiAppendMessage(asiCreateMessage(
                        'assistant',
                        `Dados de RH (PRD): ${result.first_name} ${result.last_name}, email ${result.email || '(sem email)'}, utilizador sugerido ${result.username}.\n` +
                        'Vai atribuir as funções individualmente ou por cópia de outro utilizador?',
                        {
                            actions: [ASI_USER_CREATE_MODE_INDIVIDUAL_ACTION, ASI_USER_CREATE_MODE_COPY_ACTION],
                            actionLevel: 0,
                            parentActionId: '',
                            selectionGroupKey: '__user_create_mode__'
                        }
                    ));
                    asiUpdateComposerState();
                    resolve();
                } catch (error) {
                    asiStopUserCreatePolling();
                    asiUpdateMessage(messageId, {
                        text: 'Não foi possível concluir a consulta de RH.',
                        html: asiBuildPfcgErrorHtml('Não foi possível concluir a consulta de RH.', error.message || ''),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: ASI_USER_CREATE_PERNR_INPUT };
                    asiUpdateComposerState();
                    resolve();
                } finally {
                    asiUserCreatePollingInFlight = false;
                }
            }, ASI_PFCG_POLL_INTERVAL_MS);
        });
    }

    async function asiStartUserCreatePreview() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const username = String(asiConversationState.userCreateUsername || '').trim();

        const processingMessage = asiCreateMessage('assistant', `A validar os dados em ${asiPfcgSystem}...`, {
            html: asiBuildPfcgGenericProcessingHtml(`A validar utilizador, nome e email em ${asiPfcgSystem}...`),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = {
            ...asiConversationState,
            userCreateMessageId: processingMessage.id,
            isBusy: true
        };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/user/create/rfc/preview', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({
                    system: asiPfcgSystem,
                    username,
                    first_name: String(asiConversationState.userCreateFirstName || '').trim(),
                    last_name: String(asiConversationState.userCreateLastName || '').trim(),
                    email: String(asiConversationState.userCreateEmail || '').trim(),
                    roles: Array.isArray(asiConversationState.userCreateRoles) ? asiConversationState.userCreateRoles : [],
                    department: String(asiConversationState.userCreateDepartment || '').trim(),
                    function: String(asiConversationState.userCreateFunction || '').trim()
                })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            asiConversationState = {
                ...asiConversationState,
                userCreatePreviewJobId: jobId,
                isBusy: true
            };
            asiUpdateComposerState();
            await asiPollUserCreatePreview(jobId, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível preparar a criação do utilizador em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível preparar a criação do utilizador em ${asiPfcgSystem}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    async function asiPollUserCreatePreview(jobId, messageId) {
        const startedAt = Date.now();

        asiStopUserCreatePolling();
        return new Promise((resolve) => {
            asiUserCreatePollingTimer = setInterval(async () => {
                if (asiUserCreatePollingInFlight) return;
                if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                    asiStopUserCreatePolling();
                    asiUpdateMessage(messageId, {
                        text: 'A pré-visualização está a demorar mais do que o esperado.',
                        html: asiBuildPfcgErrorHtml(
                            'A pré-visualização está a demorar mais do que o esperado.',
                            'Verifique se o worker Windows está ativo e tente novamente.'
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                    asiUpdateComposerState();
                    resolve();
                    return;
                }

                asiUserCreatePollingInFlight = true;
                try {
                    const response = await fetch(`/api/salsa-it-agent/user/create/rfc/preview/${encodeURIComponent(jobId)}`, {
                        method: 'GET',
                        headers: { 'Accept': 'application/json' }
                    });
                    const data = await response.json().catch(() => ({}));

                    if (!response.ok) {
                        throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                    }

                    if (data.state === 'pending' || data.state === 'running') {
                        return;
                    }

                    asiStopUserCreatePolling();

                    if (data.state === 'failed') {
                        asiUpdateMessage(messageId, {
                            text: `Não foi possível concluir a pré-visualização da criação em ${asiPfcgSystem}.`,
                            html: asiBuildPfcgErrorHtml(
                                `Não foi possível concluir a pré-visualização da criação em ${asiPfcgSystem}.`,
                                data.message || ''
                            ),
                            isProcessing: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                        asiUpdateComposerState();
                        resolve();
                        return;
                    }

                    const result = data && typeof data.result === 'object' ? data.result : null;
                    if (!result || result.ok !== true) {
                        const safeDetail = result && typeof result.message === 'string' ? result.message : '';
                        asiUpdateMessage(messageId, {
                            text: `Não foi possível preparar a criação do utilizador em ${asiPfcgSystem}.`,
                            html: asiBuildPfcgErrorHtml(`Não foi possível preparar a criação do utilizador em ${asiPfcgSystem}.`, safeDetail),
                            isProcessing: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                        asiUpdateComposerState();
                        resolve();
                        return;
                    }

                    asiUpdateMessage(messageId, {
                        text: `Confirme os dados antes de criar o utilizador em ${asiPfcgSystem}.`,
                        html: asiBuildUserCreatePreviewHtml(result),
                        isProcessing: false,
                        wide: true,
                        actions: [ASI_USER_CREATE_BACK_ACTION, ASI_USER_CREATE_CONFIRM_ACTION],
                        actionLevel: 0,
                        parentActionId: '',
                        selectionGroupKey: '__user_create_preview__'
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    resolve();
                } catch (error) {
                    asiStopUserCreatePolling();
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível concluir a pré-visualização da criação em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(`Não foi possível concluir a pré-visualização da criação em ${asiPfcgSystem}.`),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                    asiUpdateComposerState();
                    resolve();
                } finally {
                    asiUserCreatePollingInFlight = false;
                }
            }, ASI_PFCG_POLL_INTERVAL_MS);
        });
    }

    function asiHandleUserCreateBack() {
        if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
        asiStopUserCreatePolling();
        asiAppendMessage(asiCreateMessage('user', 'Quero rever os dados do utilizador a criar.'));
        asiStartUserCreate();
    }

    function asiHandleUserCreateModeIndividual() {
        const { input } = asiGetElements();
        asiAppendMessage(asiCreateMessage('user', 'Individual (indicar funções).'));
        asiConversationState = { ...asiConversationState, awaitingInput: ASI_USER_CREATE_ROLES_INPUT, isBusy: false };
        asiAppendMessage(asiCreateMessage(
            'assistant',
            'Quais as funções PFCG a atribuir? Se for mais de uma, separe por vírgula (envie "-" para não atribuir agora).'
        ));
        asiUpdateComposerState();
        if (input) input.focus();
    }

    function asiHandleUserCreateModeCopy() {
        const { input } = asiGetElements();
        asiAppendMessage(asiCreateMessage('user', 'Por cópia de utilizador.'));
        asiConversationState = { ...asiConversationState, awaitingInput: ASI_USER_CREATE_COPY_USER_INPUT, isBusy: false };
        asiAppendMessage(asiCreateMessage(
            'assistant',
            `Qual é o utilizador SAP a copiar as funções? (as funções ativas desse utilizador em ${asiPfcgSystem} serão atribuídas ao novo utilizador)`
        ));
        asiUpdateComposerState();
        if (input) input.focus();
    }

    async function asiFetchCopyUserDepartmentAndFunction(copyUsername) {
        // Best-effort: Departamento/Função são campos opcionais do BAPIADDR3, por
        // isso qualquer falha aqui devolve valores vazios sem bloquear o fluxo.
        const empty = { department: '', function: '' };
        try {
            const response = await fetch('/api/salsa-it-agent/user/data', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ username: copyUsername, kind: 'personal', system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) return empty;
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) return empty;

            const startedAt = Date.now();
            while ((Date.now() - startedAt) < ASI_PFCG_POLL_TIMEOUT_MS) {
                await new Promise((resolve) => setTimeout(resolve, ASI_PFCG_POLL_INTERVAL_MS));
                const p = await fetch(`/api/salsa-it-agent/user/data/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const pd = await p.json().catch(() => ({}));
                if (!p.ok) return empty;
                if (pd.state === 'pending' || pd.state === 'running') continue;
                const result = pd && typeof pd.result === 'object' ? pd.result : null;
                if (!result || result.ok !== true) return empty;
                const fields = Array.isArray(result.fields) ? result.fields : [];
                const departmentField = fields.find((f) => f && f.label === 'Departamento');
                const functionField = fields.find((f) => f && f.label === 'Funcao');
                return {
                    department: departmentField && typeof departmentField.value === 'string' ? departmentField.value.trim() : '',
                    function: functionField && typeof functionField.value === 'string' ? functionField.value.trim() : ''
                };
            }
            return empty;
        } catch (error) {
            return empty;
        }
    }

    async function asiStartUserCreateCopyRoles(copyUsername) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();

        const processingMessage = asiCreateMessage('assistant', `A procurar as funções de ${copyUsername} em ${asiPfcgSystem}...`, {
            html: asiBuildPfcgGenericProcessingHtml(`A procurar as funções de ${copyUsername} em ${asiPfcgSystem}...`),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/user/roles', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ username: copyUsername, system: asiPfcgSystem })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            const startedAt = Date.now();
            asiStopUserCreatePolling();
            const success = await new Promise((resolve) => {
                asiUserCreatePollingTimer = setInterval(async () => {
                    if (asiUserCreatePollingInFlight) return;
                    if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                        asiStopUserCreatePolling();
                        asiUpdateMessage(processingMessage.id, {
                            text: `Não consegui obter as funções de ${copyUsername} a tempo.`,
                            html: asiBuildPfcgErrorHtml(`Não consegui obter as funções de ${copyUsername} a tempo.`, 'Verifique se o worker Windows está ativo e tente novamente.'),
                            isProcessing: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: ASI_USER_CREATE_COPY_USER_INPUT };
                        asiUpdateComposerState();
                        resolve(false);
                        return;
                    }

                    asiUserCreatePollingInFlight = true;
                    try {
                        const p = await fetch(`/api/salsa-it-agent/pfcg/user/roles/${encodeURIComponent(jobId)}`, {
                            method: 'GET',
                            headers: { 'Accept': 'application/json' }
                        });
                        const pd = await p.json().catch(() => ({}));
                        if (!p.ok) {
                            throw new Error((pd && pd.detail) || `Erro HTTP ${p.status}`);
                        }
                        if (pd.state === 'pending' || pd.state === 'running') return;
                        asiStopUserCreatePolling();

                        if (pd.state === 'failed' || !pd.result || pd.result.ok !== true) {
                            const motivo = (pd.result && pd.result.message) || pd.message || 'RFC indisponível';
                            asiUpdateMessage(processingMessage.id, {
                                text: `Não consegui obter as funções de ${copyUsername} em ${asiPfcgSystem}.`,
                                html: asiBuildPfcgErrorHtml(`Não consegui obter as funções de ${copyUsername} em ${asiPfcgSystem}.`, motivo),
                                isProcessing: false
                            });
                            asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: ASI_USER_CREATE_COPY_USER_INPUT };
                            asiUpdateComposerState();
                            if (input) input.focus();
                            resolve(false);
                            return;
                        }

                        const allRoles = Array.isArray(pd.result.roles) ? pd.result.roles : [];
                        const activeRoles = allRoles.filter((r) => r.assignment_status === 'ATIVO').map((r) => r.role);
                        if (!activeRoles.length) {
                            asiUpdateMessage(processingMessage.id, {
                                text: `${copyUsername} não tem funções ativas em ${asiPfcgSystem}.`,
                                html: asiBuildPfcgErrorHtml(`${copyUsername} não tem funções ativas em ${asiPfcgSystem}.`, 'Indique outro utilizador para copiar, ou volte atrás e escolha "Individual".'),
                                isProcessing: false
                            });
                            asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: ASI_USER_CREATE_COPY_USER_INPUT };
                            asiUpdateComposerState();
                            if (input) input.focus();
                            resolve(false);
                            return;
                        }

                        asiUpdateMessage(processingMessage.id, {
                            text: `${activeRoles.length} função(ões) ativa(s) copiada(s) de ${copyUsername}: ${activeRoles.join(', ')}.`,
                            html: '',
                            isProcessing: false
                        });
                        asiConversationState = {
                            ...asiConversationState,
                            userCreateRoles: activeRoles,
                            isBusy: false
                        };
                        asiUpdateComposerState();
                        resolve(true);
                    } catch (error) {
                        asiStopUserCreatePolling();
                        asiUpdateMessage(processingMessage.id, {
                            text: `Não consegui obter as funções de ${copyUsername}.`,
                            html: asiBuildPfcgErrorHtml(`Não consegui obter as funções de ${copyUsername}.`, error.message || ''),
                            isProcessing: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: ASI_USER_CREATE_COPY_USER_INPUT };
                        asiUpdateComposerState();
                        resolve(false);
                    } finally {
                        asiUserCreatePollingInFlight = false;
                    }
                }, ASI_PFCG_POLL_INTERVAL_MS);
            });
            if (!success) return;

            const copyData = await asiFetchCopyUserDepartmentAndFunction(copyUsername);
            asiConversationState = {
                ...asiConversationState,
                userCreateDepartment: copyData.department,
                userCreateFunction: copyData.function
            };
            await asiStartUserCreatePreview();
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não consegui obter as funções de ${copyUsername}.`,
                html: asiBuildPfcgErrorHtml(`Não consegui obter as funções de ${copyUsername}.`, error.message || ''),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: ASI_USER_CREATE_COPY_USER_INPUT };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    async function asiHandleUserCreateConfirm() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const previewJobId = String(asiConversationState.userCreatePreviewJobId || '').trim();
        if (!previewJobId) {
            asiAppendMessage(asiCreateMessage(
                'assistant',
                'Não foi possível localizar a pré-visualização. Repita a preparação da criação do utilizador.'
            ));
            return;
        }
        if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }

        asiAppendMessage(asiCreateMessage('user', 'Confirmar criação'));
        const processingMessage = asiCreateMessage('assistant', `A criar o utilizador em ${asiPfcgSystem} via RFC...`, {
            html: asiBuildPfcgGenericProcessingHtml(`A criar o utilizador em ${asiPfcgSystem} via RFC...`),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/user/create/rfc/confirm', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({ preview_job_id: previewJobId })
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }
            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            await asiPollUserCreateConfirm(jobId, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível concluir a criação do utilizador em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível concluir a criação do utilizador em ${asiPfcgSystem}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    async function asiPollUserCreateConfirm(jobId, messageId) {
        const startedAt = Date.now();

        asiStopUserCreatePolling();
        return new Promise((resolve) => {
            asiUserCreatePollingTimer = setInterval(async () => {
                if (asiUserCreatePollingInFlight) return;
                if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                    asiStopUserCreatePolling();
                    asiUpdateMessage(messageId, {
                        text: 'A criação está a demorar mais do que o esperado.',
                        html: asiBuildPfcgErrorHtml(
                            'A criação está a demorar mais do que o esperado.',
                            'Verifique se o worker Windows está ativo antes de repetir a operação.'
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    resolve();
                    return;
                }

                asiUserCreatePollingInFlight = true;
                try {
                    const response = await fetch(`/api/salsa-it-agent/user/create/rfc/confirm/${encodeURIComponent(jobId)}`, {
                        method: 'GET',
                        headers: { 'Accept': 'application/json' }
                    });
                    const data = await response.json().catch(() => ({}));

                    if (!response.ok) {
                        throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                    }

                    if (data.state === 'pending' || data.state === 'running') {
                        return;
                    }

                    asiStopUserCreatePolling();

                    if (data.state === 'failed') {
                        asiUpdateMessage(messageId, {
                            text: `Não foi possível concluir a criação do utilizador em ${asiPfcgSystem}.`,
                            html: asiBuildPfcgErrorHtml(
                                `Não foi possível concluir a criação do utilizador em ${asiPfcgSystem}.`,
                                data.message || ''
                            ),
                            isProcessing: false
                        });
                        asiConversationState = { ...asiConversationState, isBusy: false };
                        asiUpdateComposerState();
                        resolve();
                        return;
                    }

                    const result = data && typeof data.result === 'object' ? data.result : {};
                    const ok = result.ok === true;

                    asiUpdateMessage(messageId, {
                        text: ok
                            ? `Utilizador ${result.username} criado com sucesso em ${asiPfcgSystem}.`
                            : `Não foi possível concluir a criação do utilizador em ${asiPfcgSystem}.`,
                        html: asiBuildUserCreateResultHtml(result),
                        isProcessing: false,
                        wide: true
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                    asiUpdateComposerState();
                    setTimeout(() => {
                        asiPresentConfiguracoesMenu();
                    }, 400);
                    resolve();
                } catch (error) {
                    asiStopUserCreatePolling();
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível concluir a criação do utilizador em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(`Não foi possível concluir a criação do utilizador em ${asiPfcgSystem}.`),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    resolve();
                } finally {
                    asiUserCreatePollingInFlight = false;
                }
            }, ASI_PFCG_POLL_INTERVAL_MS);
        });
    }

    let asiPfcgDeletePollingTimer = null;
    let asiPfcgDeletePollingInFlight = false;

    function asiStopPfcgDeletePolling() {
        if (asiPfcgDeletePollingTimer) {
            clearInterval(asiPfcgDeletePollingTimer);
            asiPfcgDeletePollingTimer = null;
        }
        asiPfcgDeletePollingInFlight = false;
    }

    function asiStartPfcgIndividualDelete() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        asiConversationState = {
            ...asiConversationState,
            pfcgDeleteRoleName: '',
            pfcgDeleteTransportMode: '',
            pfcgDeleteTransportRequestNumber: '',
            pfcgDeleteTransportRequestDescription: '',
            pfcgDeletePreviewJobId: '',
            awaitingInput: ASI_PFCG_DELETE_ROLE_NAME_INPUT,
            isBusy: false
        };
        asiAppendMessage(asiCreateMessage(
            'assistant',
            'Envie o nome da função que vamos eliminar'
        ));
        asiUpdateComposerState();
        const { input } = asiGetElements();
        if (input) input.focus();
    }

    function asiAskPfcgDeleteTransportMode() {
        asiAppendMessage(asiCreateMessage(
            'assistant',
            `Deseja utilizar ordem de transporte em ${asiPfcgSystem}?`,
            {
                actions: [ASI_PFCG_DELETE_TRANSPORT_LOCAL_ACTION, ASI_PFCG_DELETE_TRANSPORT_CREATE_ACTION, ASI_PFCG_DELETE_TRANSPORT_EXISTING_ACTION],
                actionLevel: 0,
                parentActionId: '',
                selectionGroupKey: '__pfcg_delete_transport_mode__'
            }
        ));
        asiConversationState = { ...asiConversationState, isBusy: false };
        asiUpdateComposerState();
    }

    function asiSelectPfcgDeleteTransportLocal() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiAppendMessage(asiCreateMessage('user', 'Sem transporte (Local)'));
        asiConversationState = {
            ...asiConversationState,
            pfcgDeleteTransportMode: 'LOCAL',
            pfcgDeleteTransportRequestNumber: '',
            pfcgDeleteTransportRequestDescription: '',
            isBusy: true
        };
        asiUpdateComposerState();
        asiStartPfcgDeletePreview();
    }

    function asiAskPfcgDeleteTransportCreateDescription() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiAppendMessage(asiCreateMessage('user', 'Criar nova Request'));
        asiConversationState = {
            ...asiConversationState,
            awaitingInput: ASI_PFCG_DELETE_TRANSPORT_CREATE_DESCRIPTION_INPUT,
            isBusy: false
        };
        asiAppendMessage(asiCreateMessage(
            'assistant',
            `Envie a descrição/nome para a nova Request de transporte a criar em ${asiPfcgSystem}:`
        ));
        asiUpdateComposerState();
        const { input } = asiGetElements();
        if (input) input.focus();
    }

    async function asiStartPfcgDeletePreview() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const roleName = String(asiConversationState.pfcgDeleteRoleName || '').trim();

        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        const processingMessage = asiCreateMessage('assistant', `A validar dados para eliminação da função em ${asiPfcgSystem}...`, {
            html: asiBuildPfcgGenericProcessingHtml(`A validar dados para eliminação da função em ${asiPfcgSystem}...`),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/delete/rfc/preview', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({
                    role_name: roleName,
                    system: asiPfcgSystem,
                    transport_mode: String(asiConversationState.pfcgDeleteTransportMode || 'LOCAL').trim().toUpperCase(),
                    request_number: String(asiConversationState.pfcgDeleteTransportRequestNumber || '').trim(),
                    request_description: String(asiConversationState.pfcgDeleteTransportRequestDescription || '').trim()
                })
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }

            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgDeletePreviewJobId: jobId,
                isBusy: true
            };
            asiUpdateComposerState();
            await asiPollPfcgDeletePreview(jobId, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível preparar a pré-visualização da eliminação em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível preparar a pré-visualização da eliminação em ${asiPfcgSystem}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    async function asiStartObycExcelPreview() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const breadcrumb = asiBuildQuickActionBreadcrumb('obyc-analisar', [asiPfcgSystem, 'Ficheiro Excel']);
        const pm = asiCreateMessage('assistant', 'A preparar a pré-visualização do Excel da OBYC...', {
            breadcrumb,
            html: asiBuildPfcgGenericProcessingHtml('A preparar a pré-visualização do Excel da OBYC...'),
            isProcessing: true
        });
        asiAppendMessage(pm);
        asiConversationState = {
            ...asiConversationState,
            awaitingInput: '',
            isBusy: true,
            obycExcelPreviewJobId: '',
            obycExcelValidationJobId: '',
            obycExcelFileName: '',
            obycExcelSheetName: '',
            obycExcelHeaders: [],
            obycExcelRows: [],
            obycExcelRowCount: 0
        };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/configuracoes/obyc/excel/preview', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: '{}'
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);

            const jobId = String(data.job_id || '').trim();
            if (!jobId) throw new Error('Sem job de pré-visualização do Excel.');

            asiUpdateMessage(pm.id, {
                text: 'Abra o ficheiro Excel da OBYC na janela do worker...',
                html: asiBuildPfcgGenericProcessingHtml('Abra o ficheiro Excel da OBYC na janela do worker...'),
                isProcessing: true
            });

            const started = Date.now();
            while (Date.now() - started < 120000) {
                await new Promise((resolve) => setTimeout(resolve, 1500));
                const poll = await fetch(`/api/salsa-it-agent/configuracoes/obyc/excel/preview/${encodeURIComponent(jobId)}`, {
                    headers: { 'Accept': 'application/json' }
                });
                const pollData = await poll.json().catch(() => ({}));
                if (!poll.ok) throw new Error((pollData && pollData.message) || `Erro HTTP ${poll.status}`);
                if (pollData.state === 'pending' || pollData.state === 'running') continue;
                if (pollData.state === 'failed') throw new Error(pollData.message || 'Leitura do Excel da OBYC falhou.');

                const result = pollData && typeof pollData.result === 'object' ? pollData.result : {};
                const fileName = String(result.file_name || '').trim();
                const sheetName = String(result.sheet_name || '').trim();
                const headers = Array.isArray(result.headers) ? result.headers : [];
                const rows = Array.isArray(result.all_rows) && result.all_rows.length ? result.all_rows : (Array.isArray(result.rows) ? result.rows : []);
                const rowCount = Number(result.validation_row_count || result.row_count || rows.length || 0);
                const previewCount = Number(result.preview_count || rows.length || 0);

                asiConversationState = {
                    ...asiConversationState,
                    obycExcelPreviewJobId: jobId,
                    obycExcelFileName: fileName,
                    obycExcelSheetName: sheetName,
                    obycExcelHeaders: Array.isArray(result.validation_headers) && result.validation_headers.length ? result.validation_headers : headers,
                    obycExcelRows: rows,
                    obycExcelRowCount: rowCount,
                    awaitingInput: '',
                    isBusy: false
                };

                asiUpdateMessage(pm.id, {
                    text: `Pré-visualização pronta para ${fileName || 'o Excel da OBYC'}.`,
                    breadcrumb,
                    html: asiBuildObycExcelPreviewHtml({
                        file_name: fileName,
                        sheet_name: sheetName,
                        headers,
                        rows,
                        row_count: rowCount,
                        preview_count: previewCount
                    }),
                    isProcessing: false,
                    wide: true,
                    actions: [
                        { id: 'obyc-excel-verificar', label: 'Verificar', icon: 'shield-plus', level: 0, parentActionId: 'obyc-analisar-excel', selectionGroupKey: 'obyc-excel-preview' },
                        { id: 'obyc-excel-voltar', label: 'Voltar ao menu', icon: 'analysis', level: 0, parentActionId: 'obyc-analisar-excel', selectionGroupKey: 'obyc-excel-preview' },
                    ],
                    actionLevel: 0,
                    parentActionId: 'obyc-analisar-excel',
                    selectionGroupKey: 'obyc-excel-preview'
                });
                asiUpdateComposerState();
                if (input) input.focus();
                return;
            }

            throw new Error('A leitura do Excel da OBYC expirou.');
        } catch (error) {
            asiConversationState = {
                ...asiConversationState,
                isBusy: false
            };
            asiUpdateMessage(pm.id, {
                text: 'Não foi possível ler o Excel da OBYC.',
                breadcrumb,
                html: asiBuildPfcgErrorHtml(
                    'Não foi possível ler o Excel da OBYC.',
                    error.message || ''
                ),
                isProcessing: false
            });
            asiUpdateComposerState();
            asiPresentObycAnalysisModeMenu();
            if (input) input.focus();
        }
    }

    function asiBuildObycValidationHtml(result) {
        asiEnsurePfcgResultStyles();
        asiEnsurePfcgListStyles();
        const fileName = escapeHtml(String(result && result.file_name ? result.file_name : 'Excel da OBYC').trim());
        const sheetName = escapeHtml(String(result && result.sheet_name ? result.sheet_name : '').trim());
        const table = escapeHtml(String(result && result.table ? result.table : 'T030').trim());
        const system = escapeHtml(String(result && result.system ? result.system : asiPfcgSystem).trim().toUpperCase() || asiPfcgSystem);
        const totalRows = Number(result && result.total_rows ? result.total_rows : 0);
        const validatedRows = Number(result && result.validated_rows ? result.validated_rows : 0);
        const matchedRows = Number(result && result.matched_rows ? result.matched_rows : 0);
        const missingRows = Number(result && result.missing_rows ? result.missing_rows : 0);
        const mismatchedRows = Number(result && result.mismatched_rows ? result.mismatched_rows : 0);
        const optionalRows = Number(result && result.optional_rows ? result.optional_rows : 0);
        const skippedRows = Number(result && result.skipped_rows ? result.skipped_rows : 0);
        const issues = Array.isArray(result && result.issues) ? result.issues : [];
        const hasProblems = missingRows > 0 || mismatchedRows > 0;
        const noDataOnly = validatedRows > 0 && matchedRows === 0 && mismatchedRows === 0 && missingRows > 0;
        const formatObycValue = (value) => {
            const text = String(value == null ? '' : value).trim();
            return text ? escapeHtml(text) : 'vazio';
        };
        const formatObycReason = (rawReason) => {
            if (rawReason === 'comparacao_opcional') return '⚠ Aviso';
            if (rawReason === 'nao_encontrado') return 'Sem correspondência';
            if (rawReason === 'divergente') return 'Divergente';
            return escapeHtml(rawReason || 'Sem estado');
        };
        const formatObycStatusClass = (rawReason) => {
            if (rawReason === 'comparacao_opcional') return 'asi-obyc-status-pill--warning';
            if (rawReason === 'nao_encontrado' || rawReason === 'divergente') return 'asi-obyc-status-pill--danger';
            return 'asi-obyc-status-pill--neutral';
        };
        const statusBannerHtml = noDataOnly
            ? `
                <div class="asi-pfcg-excel-summary-note" style="margin-bottom:12px;border-left:4px solid #f59e0b;padding:10px 12px;background:rgba(245,158,11,0.08);">
                    <strong>Validação concluída sem correspondência na OBYC.</strong>
                    <div style="margin-top:4px;">A execução terminou corretamente, mas nenhuma linha do Excel encontrou registo na tabela ${table} do sistema ${system}.</div>
                    <div style="margin-top:6px;">Verifique as chaves do Excel e confirme se a configuração existe no SAP antes de repetir a validação.</div>
                </div>
            `
            : '';
        const issuesHtml = issues.length > 0
            ? `
                <div class="asi-obyc-result-table-wrap">
                    <div class="asi-obyc-result-table">
                        <div class="asi-obyc-result-table-head">
                            <div>Linha</div>
                            <div>Estado</div>
                            <div>Chaves</div>
                            <div>Diferenças</div>
                        </div>
                        ${issues.map((issue) => {
                            const rowNumber = escapeHtml(String(issue && issue.row_number ? issue.row_number : '?'));
                            const rawReason = String(issue && issue.reason ? issue.reason : '');
                            const filters = Array.isArray(issue && issue.filters) ? issue.filters : [];
                            const differences = Array.isArray(issue && issue.differences) ? issue.differences : [];
                            const keysText = filters.length > 0
                                ? filters.map((filter) => `${escapeHtml(String(filter.field || ''))}=${escapeHtml(String(filter.value || ''))}`).join(' · ')
                                : 'Sem chaves';
                            const differencesText = differences.length > 0
                                ? differences.map((diff) => `${escapeHtml(String(diff.field || ''))}: ${formatObycValue(diff.excel)} → ${formatObycValue(diff.sap)}`).join(' · ')
                                : (rawReason === 'nao_encontrado' ? 'Nenhum registo encontrado na tabela SAP.' : 'Sem diferenças registadas.');
                            return `
                                <div class="asi-obyc-result-table-row ${formatObycStatusClass(rawReason)}">
                                    <div class="asi-obyc-result-table-cell asi-obyc-result-table-cell--row">${rowNumber}</div>
                                    <div class="asi-obyc-result-table-cell">
                                        <span class="asi-obyc-status-pill ${formatObycStatusClass(rawReason)}">${formatObycReason(rawReason)}</span>
                                    </div>
                                    <div class="asi-obyc-result-table-cell asi-obyc-result-table-cell--keys">${keysText}</div>
                                    <div class="asi-obyc-result-table-cell asi-obyc-result-table-cell--diff">${differencesText}</div>
                                </div>
                            `;
                        }).join('')}
                    </div>
                </div>
            `
            : '<div class="asi-pfcg-list-empty">Sem divergências encontradas.</div>';

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-obyc-header">
                    <div>
                        <div class="asi-pfcg-result-heading" style="color:${hasProblems ? '#b45309' : '#16a34a'};">✓ Validação da OBYC concluída</div>
                        <div class="asi-obyc-subtitle">${fileName}</div>
                    </div>
                    <div class="asi-obyc-header-meta">${system} · ${table}</div>
                </div>
                <div class="asi-pfcg-result-shell">
                    ${statusBannerHtml}
                    <div class="asi-obyc-summary-block">
                        <div class="asi-obyc-summary-title">Contexto</div>
                        <div class="asi-obyc-summary-grid asi-obyc-summary-grid--context">
                            <div class="asi-obyc-summary-item"><div class="asi-obyc-summary-label">Ficheiro</div><div class="asi-obyc-summary-value">${fileName}</div></div>
                            <div class="asi-obyc-summary-item"><div class="asi-obyc-summary-label">Folha</div><div class="asi-obyc-summary-value">${sheetName || 'Folha principal'}</div></div>
                            <div class="asi-obyc-summary-item"><div class="asi-obyc-summary-label">Sistema</div><div class="asi-obyc-summary-value">${system}</div></div>
                            <div class="asi-obyc-summary-item"><div class="asi-obyc-summary-label">Tabela</div><div class="asi-obyc-summary-value">${table}</div></div>
                        </div>
                    </div>
                    <div class="asi-obyc-summary-block">
                        <div class="asi-obyc-summary-title">KPIs</div>
                        <div class="asi-obyc-summary-grid asi-obyc-summary-grid--kpi">
                            <div class="asi-obyc-summary-item"><div class="asi-obyc-summary-label">Linhas no ficheiro</div><div class="asi-obyc-summary-value">${totalRows}</div></div>
                            <div class="asi-obyc-summary-item"><div class="asi-obyc-summary-label">Verificadas</div><div class="asi-obyc-summary-value">${validatedRows}</div></div>
                            <div class="asi-obyc-summary-item"><div class="asi-obyc-summary-label">Coincidentes</div><div class="asi-obyc-summary-value">${matchedRows}</div></div>
                            <div class="asi-obyc-summary-item"><div class="asi-obyc-summary-label">Comparações opcionais</div><div class="asi-obyc-summary-value">${optionalRows}</div></div>
                            <div class="asi-obyc-summary-item"><div class="asi-obyc-summary-label">Sem correspondência</div><div class="asi-obyc-summary-value">${missingRows}</div></div>
                            <div class="asi-obyc-summary-item"><div class="asi-obyc-summary-label">Divergentes</div><div class="asi-obyc-summary-value">${mismatchedRows}</div></div>
                            <div class="asi-obyc-summary-item"><div class="asi-obyc-summary-label">Ignoradas</div><div class="asi-obyc-summary-value">${skippedRows}</div></div>
                        </div>
                    </div>
                    ${result && result.message ? `<div class="asi-obyc-summary-note">${escapeHtml(String(result.message))}</div>` : ''}
                    ${issuesHtml}
                </div>
            </div>
        `;
    }

    async function asiStartObycExcelValidation() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const previewJobId = String(asiConversationState.obycExcelPreviewJobId || '').trim();
        const fileName = String(asiConversationState.obycExcelFileName || '').trim();
        const previewData = {
            file_name: fileName,
            sheet_name: String(asiConversationState.obycExcelSheetName || '').trim(),
            headers: Array.isArray(asiConversationState.obycExcelHeaders) ? asiConversationState.obycExcelHeaders : [],
            rows: Array.isArray(asiConversationState.obycExcelRows) ? asiConversationState.obycExcelRows : [],
            row_count: Number(asiConversationState.obycExcelRowCount || 0)
        };
        if (!previewJobId) {
            asiAppendMessage(asiCreateMessage('assistant', 'Não existe um Excel carregado para validar.', {
                breadcrumb: asiBuildQuickActionBreadcrumb('obyc-analisar', [asiPfcgSystem, 'Ficheiro Excel']),
                html: asiBuildPfcgErrorHtml(
                    'Não existe um Excel carregado para validar.',
                    'Abra primeiro um ficheiro Excel da OBYC.'
                )
            }));
            asiUpdateComposerState();
            return;
        }

        const breadcrumb = asiBuildQuickActionBreadcrumb('obyc-analisar', [asiPfcgSystem, 'Ficheiro Excel', 'Validar']);
        const pm = asiCreateMessage('assistant', `A validar o Excel da OBYC em ${asiPfcgSystem}...`, {
            breadcrumb,
            html: asiBuildPfcgGenericProcessingHtml(`A validar o Excel da OBYC em ${asiPfcgSystem}...`),
            isProcessing: true
        });
        asiAppendMessage(pm);
        asiConversationState = {
            ...asiConversationState,
            awaitingInput: '',
            isBusy: true
        };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/configuracoes/obyc/excel/validate', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({
                    preview_job_id: previewJobId,
                    preview_data: previewData,
                    system: asiPfcgSystem,
                    table: 'T030'
                })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);

            const jobId = String(data.job_id || '').trim();
            if (!jobId) throw new Error('Sem job de validação do Excel.');

            asiUpdateMessage(pm.id, {
                text: `A validar o ficheiro ${fileName || 'Excel da OBYC'}...`,
                html: asiBuildPfcgGenericProcessingHtml(`A validar o ficheiro ${fileName || 'Excel da OBYC'}...`),
                isProcessing: true
            });

            const started = Date.now();
            while (Date.now() - started < 120000) {
                await new Promise((resolve) => setTimeout(resolve, 1500));
                const poll = await fetch(`/api/salsa-it-agent/configuracoes/obyc/excel/validate/${encodeURIComponent(jobId)}`, {
                    headers: { 'Accept': 'application/json' }
                });
                const pollData = await poll.json().catch(() => ({}));
                if (!poll.ok) throw new Error((pollData && pollData.message) || `Erro HTTP ${poll.status}`);
                if (pollData.state === 'pending' || pollData.state === 'running') continue;
                if (pollData.state === 'failed') throw new Error(pollData.message || 'Validação do Excel da OBYC falhou.');

                const result = pollData && typeof pollData.result === 'object' ? pollData.result : {};
                asiConversationState = {
                    ...asiConversationState,
                    obycExcelValidationJobId: jobId,
                    isBusy: false
                };
                asiUpdateMessage(pm.id, {
                    text: result.message || `Validação concluída para ${fileName || 'o Excel da OBYC'}.`,
                    breadcrumb,
                    html: asiBuildObycValidationHtml(result),
                    isProcessing: false,
                    wide: true,
                    actions: [
                        { id: 'obyc-excel-configurar', label: 'Configurar', icon: 'settings', level: 0, parentActionId: 'obyc-analisar-excel', selectionGroupKey: 'obyc-excel-validation' },
                        { id: 'obyc-excel-voltar', label: 'Voltar ao menu', icon: 'analysis', level: 0, parentActionId: 'obyc-analisar-excel', selectionGroupKey: 'obyc-excel-validation' },
                    ],
                    actionLevel: 0,
                    parentActionId: 'obyc-analisar-excel',
                    selectionGroupKey: 'obyc-excel-validation'
                });
                asiUpdateComposerState();
                if (input) input.focus();
                return;
            }

            throw new Error('A validação do Excel OBYC expirou.');
        } catch (error) {
            asiConversationState = {
                ...asiConversationState,
                isBusy: false
            };
            asiUpdateMessage(pm.id, {
                text: 'Não foi possível validar o Excel da OBYC.',
                breadcrumb,
                html: asiBuildPfcgErrorHtml(
                    'Não foi possível validar o Excel da OBYC.',
                    error.message || ''
                ),
                isProcessing: false
            });
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    // ==========================================
    // CADEIAS DE PESQUISA (OTPM) - WORKFLOW E UI
    // ==========================================

    function asiStartOtpmWorkflow() {
        const breadcrumb = ['Configurações', 'Cadeias de Pesquisa (OTPM)'];
        asiConfigContext = 'otpm';
        asiConversationState = {
            ...asiConversationState,
            otpmEnvironment: 'DEV',
            otpmSelectionId: '',
            otpmExcelFileName: '',
            otpmExcelPath: '',
            otpmValidationResult: null,
            otpmDryRunResult: null,
            otpmValidateJobId: '',
            otpmDryRunJobId: '',
            otpmExecuteJobId: '',
            isBusy: false
        };

        asiAppendMessage(asiCreateMessage('user', 'Cadeias de Pesquisa'));
        asiAppendMessage(asiCreateMessage('assistant', 'Gestão de Cadeias de Pesquisa (OTPM) em ambiente **DEV**.\nCarregue o ficheiro Excel com as cadeias para validar via RFC ou selecione via worker Windows:', {
            breadcrumb,
            actions: [
                { id: 'otpm-upload-excel', label: 'Carregar Ficheiro Excel', icon: 'upload', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-file-select' },
                { id: 'otpm-select-excel', label: 'Selecionar no Worker', icon: 'upload', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-file-select' },
                { id: 'otpm-voltar', label: '← Voltar', icon: 'analysis', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-file-select' }
            ],
            actionLevel: 0,
            parentActionId: 'otpm-cadeias-pesquisa',
            selectionGroupKey: 'otpm-file-select'
        }));
        asiUpdateComposerState();
    }

    function asiTriggerOtpmFileUpload() {
        let fileInput = document.getElementById('asi-otpm-file-input');
        if (!fileInput) {
            fileInput = document.createElement('input');
            fileInput.type = 'file';
            fileInput.id = 'asi-otpm-file-input';
            fileInput.accept = '.xlsx,.xls';
            fileInput.style.display = 'none';
            document.body.appendChild(fileInput);
        }

        fileInput.value = '';
        fileInput.onchange = async (e) => {
            const file = e.target.files && e.target.files[0];
            if (!file) return;
            await asiUploadOtpmFile(file);
        };
        fileInput.click();
    }

    async function asiUploadOtpmFile(file) {
        const breadcrumb = ['Configurações', 'Cadeias de Pesquisa (OTPM)', 'Upload'];
        const pm = asiCreateMessage('assistant', `A enviar ficheiro **${file.name}**...`, {
            breadcrumb,
            html: asiBuildPfcgGenericProcessingHtml(`A enviar ficheiro **${escapeHtml(file.name)}**...`),
            isProcessing: true
        });
        asiAppendMessage(pm);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const formData = new FormData();
            formData.append('file', file);

            const response = await fetch('/api/salsa-it-agent/otpm/upload', {
                method: 'POST',
                body: formData
            });

            const data = await response.json().catch(() => ({}));
            if (!response.ok) throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);

            const selectionId = String(data.selection_id || '').trim();
            const fileName = String(data.file_name || file.name).trim();

            asiConversationState = {
                ...asiConversationState,
                otpmSelectionId: selectionId,
                otpmExcelFileName: fileName,
                otpmExcelPath: data.windows_path || '',
                isBusy: false
            };

            asiUpdateMessage(pm.id, {
                text: `Ficheiro **${fileName}** carregado com sucesso. A iniciar validação RFC em DEV...`,
                html: asiBuildPfcgGenericProcessingHtml(`Ficheiro **${escapeHtml(fileName)}** pronto. A iniciar validação RFC em DEV...`),
                isProcessing: true
            });

            await asiStartOtpmValidation(selectionId, fileName, pm.id);
        } catch (error) {
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateMessage(pm.id, {
                text: `Falha no upload do Excel: ${error.message}`,
                breadcrumb,
                html: asiBuildPfcgErrorHtml('Falha no upload do Excel', error.message),
                isProcessing: false,
                actions: [
                    { id: 'otpm-upload-excel', label: 'Tentar Novamente', icon: 'upload', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-file-select' },
                    { id: 'otpm-voltar', label: '← Voltar', icon: 'analysis', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-file-select' }
                ],
                selectionGroupKey: 'otpm-file-select'
            });
            asiUpdateComposerState();
        }
    }

    async function asiStartOtpmWindowsFileSelect() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const breadcrumb = ['Configurações', 'Cadeias de Pesquisa (OTPM)', 'Seleção no Worker'];
        const pm = asiCreateMessage('assistant', 'A abrir seletor de ficheiros no worker Windows...', {
            breadcrumb,
            html: asiBuildPfcgGenericProcessingHtml('Abra a janela do worker para escolher o ficheiro Excel...'),
            isProcessing: true
        });
        asiAppendMessage(pm);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/create/select-excel', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: '{}'
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);

            const jobId = String(data.job_id || '').trim();
            if (!jobId) throw new Error('Sem job_id para seleção de ficheiro.');

            const startedAt = Date.now();
            while (Date.now() - startedAt < 120000) {
                await new Promise((resolve) => setTimeout(resolve, 1500));
                const pollRes = await fetch(`/api/salsa-it-agent/pfcg/create/select-excel/${encodeURIComponent(jobId)}`, {
                    headers: { 'Accept': 'application/json' }
                });
                const pollData = await pollRes.json().catch(() => ({}));
                if (!pollRes.ok) throw new Error((pollData && pollData.detail) || `Erro HTTP ${pollRes.status}`);
                if (pollData.state === 'pending' || pollData.state === 'running') continue;
                if (pollData.state === 'failed') throw new Error(pollData.message || 'Seleção do ficheiro cancelada ou com erro.');

                const fileName = String(pollData.file_name || '').trim();
                const selectionId = String(pollData.selection_id || jobId).trim();

                asiConversationState = {
                    ...asiConversationState,
                    otpmSelectionId: selectionId,
                    otpmExcelFileName: fileName,
                    isBusy: false
                };

                asiUpdateMessage(pm.id, {
                    text: `Ficheiro **${fileName}** selecionado. A iniciar validação RFC em DEV...`,
                    html: asiBuildPfcgGenericProcessingHtml(`Ficheiro **${escapeHtml(fileName)}** pronto. A iniciar validação RFC em DEV...`),
                    isProcessing: true
                });

                await asiStartOtpmValidation(selectionId, fileName, pm.id);
                return;
            }
            throw new Error('Seleção de ficheiro expirou.');
        } catch (error) {
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateMessage(pm.id, {
                text: `Erro na seleção do ficheiro: ${error.message}`,
                breadcrumb,
                html: asiBuildPfcgErrorHtml('Erro na seleção de ficheiro', error.message),
                isProcessing: false,
                actions: [
                    { id: 'otpm-select-excel', label: 'Tentar Novamente', icon: 'upload', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-file-select' },
                    { id: 'otpm-voltar', label: '← Voltar', icon: 'analysis', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-file-select' }
                ],
                selectionGroupKey: 'otpm-file-select'
            });
            asiUpdateComposerState();
        }
    }

    async function asiStartOtpmValidation(selectionId, fileName, messageId) {
        const breadcrumb = ['Configurações', 'Cadeias de Pesquisa (OTPM)', 'Validação RFC'];
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/otpm/validate', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({
                    selection_id: selectionId,
                    environment: 'DEV'
                })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);

            const jobId = String(data.job_id || '').trim();
            if (!jobId) throw new Error('Sem job_id de validação.');

            asiConversationState = { ...asiConversationState, otpmValidateJobId: jobId };

            const startedAt = Date.now();
            while (Date.now() - startedAt < 120000) {
                await new Promise((resolve) => setTimeout(resolve, 1500));
                const pollRes = await fetch(`/api/salsa-it-agent/otpm/validate/${encodeURIComponent(jobId)}`, {
                    headers: { 'Accept': 'application/json' }
                });
                const pollData = await pollRes.json().catch(() => ({}));
                if (!pollRes.ok) throw new Error((pollData && pollData.detail) || `Erro HTTP ${pollRes.status}`);
                if (pollData.state === 'pending' || pollData.state === 'running') continue;
                if (pollData.state === 'failed') throw new Error(pollData.message || 'Validação RFC falhou.');

                const result = pollData.result || {};
                asiConversationState = {
                    ...asiConversationState,
                    otpmValidationResult: result,
                    isBusy: false
                };

                asiUpdateMessage(messageId, {
                    text: `Validação RFC concluída para **${fileName}**.`,
                    breadcrumb,
                    html: asiBuildOtpmValidationResultHtml(result),
                    isProcessing: false,
                    wide: false,
                    actions: [
                        { id: 'otpm-dry-run', label: 'Simular Criação (Dry-Run)', icon: 'shield-plus', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-action' },
                        { id: 'otpm-voltar', label: '← Voltar ao Menu', icon: 'analysis', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-action' }
                    ],
                    selectionGroupKey: 'otpm-action'
                });
                asiUpdateComposerState();
                return;
            }
            throw new Error('A validação RFC demorou mais que o esperado (timeout).');
        } catch (error) {
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateMessage(messageId, {
                text: `Erro na validação RFC: ${error.message}`,
                breadcrumb,
                html: asiBuildPfcgErrorHtml('Erro na validação RFC de Cadeias OTPM', error.message),
                isProcessing: false,
                wide: false,
                actions: [
                    { id: 'otpm-voltar', label: '← Voltar', icon: 'analysis', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-action' }
                ],
                selectionGroupKey: 'otpm-action'
            });
            asiUpdateComposerState();
        }
    }

    async function asiStartOtpmDryRun() {
        const selectionId = String(asiConversationState.otpmSelectionId || '').trim();
        const fileName = String(asiConversationState.otpmExcelFileName || 'Excel').trim();
        if (!selectionId) {
            asiAppendMessage(asiCreateMessage('assistant', 'Seleção de ficheiro não encontrada. Inicie novamente o fluxo.'));
            return;
        }

        const breadcrumb = ['Configurações', 'Cadeias de Pesquisa (OTPM)', 'Simulação Dry-Run'];
        asiAppendMessage(asiCreateMessage('user', 'Simular Criação (Dry-Run)'));

        const pm = asiCreateMessage('assistant', 'A preparar simulação de criação (Dry-Run)...', {
            breadcrumb,
            html: asiBuildPfcgGenericProcessingHtml('A simular criação e atribuição em modo seguro (Dry-Run)...'),
            isProcessing: true
        });
        asiAppendMessage(pm);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/otpm/dry-run', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({
                    selection_id: selectionId,
                    environment: 'DEV'
                })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);

            const jobId = String(data.job_id || '').trim();
            if (!jobId) throw new Error('Sem job_id de Dry-Run.');

            asiConversationState = { ...asiConversationState, otpmDryRunJobId: jobId };

            const startedAt = Date.now();
            while (Date.now() - startedAt < 120000) {
                await new Promise((resolve) => setTimeout(resolve, 1500));
                const pollRes = await fetch(`/api/salsa-it-agent/otpm/dry-run/${encodeURIComponent(jobId)}`, {
                    headers: { 'Accept': 'application/json' }
                });
                const pollData = await pollRes.json().catch(() => ({}));
                if (!pollRes.ok) throw new Error((pollData && pollData.detail) || `Erro HTTP ${pollRes.status}`);
                if (pollData.state === 'pending' || pollData.state === 'running') continue;
                if (pollData.state === 'failed') throw new Error(pollData.message || 'Simulação Dry-Run falhou.');

                const result = pollData.result || {};
                asiConversationState = {
                    ...asiConversationState,
                    otpmDryRunResult: result,
                    isBusy: false
                };

                asiUpdateMessage(pm.id, {
                    text: 'Simulação Dry-Run concluída.',
                    breadcrumb,
                    html: asiBuildOtpmDryRunResultHtml(result),
                    isProcessing: false,
                    wide: false,
                    actions: [
                        { id: 'otpm-confirm-create', label: 'Aprovar e Executar Criação', icon: 'shield-plus', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-confirm' },
                        { id: 'otpm-voltar', label: '← Cancelar / Voltar', icon: 'analysis', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-confirm' }
                    ],
                    selectionGroupKey: 'otpm-confirm'
                });
                asiUpdateComposerState();
                return;
            }
            throw new Error('A simulação Dry-Run demorou mais que o esperado (timeout).');
        } catch (error) {
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateMessage(pm.id, {
                text: `Erro no Dry-Run: ${error.message}`,
                breadcrumb,
                html: asiBuildPfcgErrorHtml('Erro na Simulação Dry-Run', error.message),
                isProcessing: false,
                wide: false,
                actions: [
                    { id: 'otpm-voltar', label: '← Voltar', icon: 'analysis', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-confirm' }
                ],
                selectionGroupKey: 'otpm-confirm'
            });
            asiUpdateComposerState();
        }
    }

    async function asiStartOtpmExecute() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const dryRunJobId = String(asiConversationState.otpmDryRunJobId || '').trim();
        const selectionId = String(asiConversationState.otpmSelectionId || '').trim();
        if (!dryRunJobId) {
            asiAppendMessage(asiCreateMessage('assistant', 'Simulação Dry-Run não localizada. Execute a simulação primeiro.'));
            return;
        }

        const breadcrumb = ['Configurações', 'Cadeias de Pesquisa (OTPM)', 'Execução Aprovada'];
        asiAppendMessage(asiCreateMessage('user', 'Aprovar e Executar Criação'));

        const pm = asiCreateMessage('assistant', 'A submeter criação para o worker Windows (SAP GUI)...', {
            breadcrumb,
            html: asiBuildPfcgGenericProcessingHtml('Criação aprovada. A executar no worker SAP em DEV...'),
            isProcessing: true
        });
        asiAppendMessage(pm);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/otpm/confirm', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({
                    dry_run_job_id: dryRunJobId,
                    selection_id: selectionId,
                    environment: 'DEV'
                })
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok) throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);

            const jobId = String(data.job_id || '').trim();
            if (!jobId) throw new Error('Sem job_id de execução.');

            asiConversationState = { ...asiConversationState, otpmExecuteJobId: jobId };

            const startedAt = Date.now();
            while (Date.now() - startedAt < 180000) {
                await new Promise((resolve) => setTimeout(resolve, 2000));
                const pollRes = await fetch(`/api/salsa-it-agent/otpm/confirm/${encodeURIComponent(jobId)}`, {
                    headers: { 'Accept': 'application/json' }
                });
                const pollData = await pollRes.json().catch(() => ({}));
                if (!pollRes.ok) throw new Error((pollData && pollData.detail) || `Erro HTTP ${pollRes.status}`);
                if (pollData.state === 'pending' || pollData.state === 'running') continue;
                if (pollData.state === 'failed') throw new Error(pollData.message || 'Execução no worker falhou.');

                const result = pollData.result || {};
                asiConversationState = { ...asiConversationState, isBusy: false };

                asiUpdateMessage(pm.id, {
                    text: 'Processo concluído pelo worker SAP.',
                    breadcrumb,
                    html: asiBuildOtpmExecutionResultHtml(result),
                    isProcessing: false,
                    wide: false,
                    actions: [
                        { id: 'otpm-voltar', label: '← Voltar ao Menu', icon: 'analysis', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-done' }
                    ],
                    selectionGroupKey: 'otpm-done'
                });
                asiUpdateComposerState();
                return;
            }
            throw new Error('A execução demorou mais que o esperado (timeout).');
        } catch (error) {
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateMessage(pm.id, {
                text: `Erro na execução: ${error.message}`,
                breadcrumb,
                html: asiBuildPfcgErrorHtml('Erro na Execução SAP', error.message),
                isProcessing: false,
                wide: false,
                actions: [
                    { id: 'otpm-voltar', label: '← Voltar', icon: 'analysis', level: 0, parentActionId: 'otpm-cadeias-pesquisa', selectionGroupKey: 'otpm-done' }
                ],
                selectionGroupKey: 'otpm-done'
            });
            asiUpdateComposerState();
        }
    }

    function asiBuildOtpmValidationResultHtml(result) {
        asiEnsurePfcgResultStyles();
        const summary = result.summary || {};
        const totalChains = summary.total_chains_in_excel || 0;
        const totalAssigns = summary.total_assignments_in_excel || 0;
        const missingTpama = summary.tpama_missing || 0;
        const missingT028p = summary.t028p_missing || 0;
        const ignoredChains = summary.ignored_chains || 0;

        const chains = Array.isArray(result.chains) ? result.chains : [];

        const chainItemsHtml = chains.map(c => {
            const panam = escapeHtml(c.panam || '');
            const tpamaStatus = String(c.tpama_status || 'NÃO EXISTE').toUpperCase();
            const t028pStatus = String(c.t028p_status || 'NÃO EXISTE').toUpperCase();

            const isTpamaOk = tpamaStatus === 'EXISTE';
            const isT028pOk = t028pStatus === 'EXISTE';
            const isT028pPartial = t028pStatus.indexOf('PARCIAL') >= 0;

            const tpamaPill = `<span class="asi-pfcg-result-pill ${isTpamaOk ? 'asi-pfcg-result-pill--success' : 'asi-pfcg-result-pill--warning'}" style="font-size:10px;padding:1px 6px;">TPAMA: ${tpamaStatus}</span>`;
            const t028pPillClass = isT028pOk ? 'asi-pfcg-result-pill--success' : (isT028pPartial ? 'asi-pfcg-result-pill--warning' : 'asi-pfcg-result-pill--warning');
            const t028pPill = `<span class="asi-pfcg-result-pill ${t028pPillClass}" style="font-size:10px;padding:1px 6px;">T028P: ${t028pStatus}</span>`;

            const assignments = Array.isArray(c.assignments) ? c.assignments : [];
            const assignRows = assignments.map(a => {
                const b = escapeHtml(a.bukrs || '');
                const h = escapeHtml(a.hbkid || '');
                const k = escapeHtml(a.hktid || '');
                const v = escapeHtml(a.vgext || '');
                const r = escapeHtml(a.intag || '');
                const st = a.status === 'EXISTE' ? '✓' : '✗';
                const stCol = a.status === 'EXISTE' ? '#16a34a' : '#d97706';
                return `<div style="font-size:11px;color:#475569;display:flex;justify-content:space-between;padding:2px 0;">
                    <span>${b} · ${h}${k ? '/' + k : ''} · ${v} · Regra: ${r}</span>
                    <span style="color:${stCol};font-weight:600;">${st} ${escapeHtml(a.status || '')}</span>
                </div>`;
            }).join('');

            return `
                <div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:6px;padding:8px;margin-bottom:6px;">
                    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">
                        <span style="font-weight:700;font-size:12px;color:#1e293b;">${panam}</span>
                        <div style="display:flex;gap:4px;">${tpamaPill}${t028pPill}</div>
                    </div>
                    <div style="font-size:11px;color:#64748b;margin-bottom:4px;">
                        Padrão: <code>${escapeHtml(c.regex || '-')}</code> | Destino: <code>${escapeHtml(c.mapex || '-')}</code>
                    </div>
                    ${assignments.length ? `<div style="border-top:1px dashed #cbd5e1;padding-top:4px;margin-top:4px;">${assignRows}</div>` : ''}
                </div>
            `;
        }).join('');

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#0284c7;">✓ Auditoria RFC OTPM (DEV)</div>
                    <span class="asi-pfcg-result-pill asi-pfcg-result-pill--success">VALIDADO</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid" style="grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 6px; margin-bottom: 8px;">
                        <div><strong style="font-size:11px;color:#64748b;">Cadeias no Ficheiro:</strong> <span style="font-size:12px;font-weight:600;">${totalChains}</span></div>
                        <div><strong style="font-size:11px;color:#64748b;">Atribuições:</strong> <span style="font-size:12px;font-weight:600;">${totalAssigns}</span></div>
                        <div><strong style="font-size:11px;color:#64748b;">Em falta TPAMA:</strong> <span style="font-size:12px;font-weight:600;color:${missingTpama ? '#d97706' : '#16a34a'};">${missingTpama}</span></div>
                        <div><strong style="font-size:11px;color:#64748b;">Em falta T028P:</strong> <span style="font-size:12px;font-weight:600;color:${missingT028p ? '#d97706' : '#16a34a'};">${missingT028p}</span></div>
                    </div>
                    ${ignoredChains ? `<div style="font-size:11px;color:#64748b;margin-bottom:8px;"><em>Linhas ignoradas (exemplo / fidelidade): ${ignoredChains}</em></div>` : ''}
                    <div style="max-height:220px;overflow-y:auto;padding-right:4px;">
                        ${chainItemsHtml || '<div style="font-size:12px;color:#64748b;">Nenhuma cadeia encontrada no ficheiro.</div>'}
                    </div>
                </div>
            </div>
        `;
    }

    function asiBuildOtpmDryRunResultHtml(result) {
        asiEnsurePfcgResultStyles();
        const totalCreateChains = Number(result.total_chains_to_create || 0);
        const totalCreateAssigns = Number(result.total_assignments_to_create || 0);
        const actions = Array.isArray(result.actions) ? result.actions : [];

        const actionRows = actions.slice(0, 10).map(a => {
            const typePill = a.action_type === 'CREATE_CHAIN' ? 'CRIAR CADEIA' : 'ATRIBUIR REGRA';
            const col = a.action_type === 'CREATE_CHAIN' ? '#0284c7' : '#059669';
            return `<div style="font-size:11px;color:#334155;display:flex;justify-content:space-between;padding:3px 0;border-bottom:1px solid #f1f5f9;">
                <span style="font-weight:600;color:${col};">${typePill}: ${escapeHtml(a.panam || '')}</span>
                <span style="color:#64748b;">${escapeHtml(a.rule || a.target || '')}</span>
            </div>`;
        }).join('');

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:#16a34a;">✓ Simulação Dry-Run Concluída</div>
                    <span class="asi-pfcg-result-pill asi-pfcg-result-pill--success">DRY-RUN OK</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div class="asi-pfcg-result-grid" style="grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 6px; margin-bottom: 8px;">
                        <div><strong style="font-size:11px;color:#64748b;">Novas Cadeias (TPAMA):</strong> <span style="font-size:12px;font-weight:600;color:#0284c7;">${totalCreateChains}</span></div>
                        <div><strong style="font-size:11px;color:#64748b;">Novas Atribuições (T028P):</strong> <span style="font-size:12px;font-weight:600;color:#059669;">${totalCreateAssigns}</span></div>
                    </div>
                    <div style="font-size:11px;color:#475569;margin-bottom:6px;"><strong>Prévia de Ações a Executar no SAP DEV:</strong></div>
                    <div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:6px;padding:6px;max-height:160px;overflow-y:auto;">
                        ${actionRows || '<div style="font-size:11px;color:#64748b;">Nenhuma ação necessária (todas já existem).</div>'}
                    </div>
                    <div style="margin-top:8px;padding:6px;background:#fef3c7;border-left:3px solid #d97706;border-radius:4px;font-size:11px;color:#92400e;">
                        <strong>Atenção:</strong> A execução irá automatizar a criação via SAP GUI no ambiente DEV. Confirme para prosseguir.
                    </div>
                </div>
            </div>
        `;
    }

    function asiBuildOtpmExecutionResultHtml(result) {
        asiEnsurePfcgResultStyles();
        const ok = result.ok === true || result.status === 'SUCCESS';
        const accent = ok ? '#16a34a' : '#d97706';
        const statusText = ok ? 'CONCLUÍDO' : 'ATENÇÃO';
        const pillClass = ok ? 'asi-pfcg-result-pill--success' : 'asi-pfcg-result-pill--warning';

        return `
            <div class="asi-pfcg-result-card">
                <div class="asi-pfcg-result-heading-row">
                    <div class="asi-pfcg-result-heading" style="color:${accent};">✓ Execução OTPM Concluída</div>
                    <span class="asi-pfcg-result-pill ${pillClass}">${statusText}</span>
                </div>
                <div class="asi-pfcg-result-shell">
                    <div style="font-size:12px;color:#1e293b;margin-bottom:6px;">${escapeHtml(result.message || 'Processamento concluído pelo worker SAP.')}</div>
                    ${result.created_chains ? `<div style="font-size:11px;color:#475569;">Cadeias criadas: <strong>${result.created_chains}</strong></div>` : ''}
                    ${result.created_assignments ? `<div style="font-size:11px;color:#475569;">Atribuições criadas: <strong>${result.created_assignments}</strong></div>` : ''}
                </div>
            </div>
        `;
    }

    async function asiPollPfcgDeletePreview(jobId, messageId) {
        const startedAt = Date.now();

        asiStopPfcgDeletePolling();
        asiPfcgDeletePollingTimer = setInterval(async () => {
            if (asiPfcgDeletePollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgDeletePolling();
                asiUpdateMessage(messageId, {
                    text: 'A validação está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A validação está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo antes de repetir a operação.'
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                return;
            }

            asiPfcgDeletePollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/delete/rfc/preview/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }

                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgDeletePolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível validar os dados da função em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(
                            `Não foi possível validar os dados da função em ${asiPfcgSystem}.`,
                            data.message || ''
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : {};
                if (!result.ok && result.status === 'NOT_FOUND') {
                    asiUpdateMessage(messageId, {
                        text: result.message || `A função não existe no ambiente DEV.`,
                        html: asiBuildPfcgErrorHtml(
                            `Função não encontrada em ${asiPfcgSystem}`,
                            result.message || 'A função informada não existe no ambiente DEV.'
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    setTimeout(() => {
                        asiPresentConfiguracoesMenu();
                    }, 400);
                    return;
                }

                if (!result.ok) {
                    asiUpdateMessage(messageId, {
                        text: result.message || `A validação da função em ${asiPfcgSystem} devolveu erro.`,
                        html: asiBuildPfcgErrorHtml(
                            `Não é possível eliminar a função em ${asiPfcgSystem}`,
                            result.message || 'Verifique as mensagens de erro antes de prosseguir.'
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                asiUpdateMessage(messageId, {
                    text: `Confirme os dados antes de eliminar a função em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgDeletePreviewHtml(result),
                    isProcessing: false,
                    wide: true,
                    actions: [ASI_PFCG_DELETE_BACK_ACTION, ASI_PFCG_DELETE_CONFIRM_ACTION],
                    actionLevel: 0,
                    parentActionId: '',
                    selectionGroupKey: '__pfcg_delete_preview__'
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } catch (error) {
                asiStopPfcgDeletePolling();
                asiUpdateMessage(messageId, {
                    text: `Não foi possível validar os dados da função em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgErrorHtml(`Não foi possível validar os dados da função em ${asiPfcgSystem}.`),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } finally {
                asiPfcgDeletePollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiHandlePfcgDeleteConfirm() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const previewJobId = String(asiConversationState.pfcgDeletePreviewJobId || '').trim();
        if (!previewJobId) {
            asiAppendMessage(asiCreateMessage(
                'assistant',
                'Não foi possível localizar a pré-visualização. Repita a preparação da eliminação individual.'
            ));
            return;
        }

        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        asiAppendMessage(asiCreateMessage('user', 'Confirmar eliminação'));
        const processingMessage = asiCreateMessage('assistant', `A eliminar a função em ${asiPfcgSystem} via RFC...`, {
            html: asiBuildPfcgGenericProcessingHtml(`A eliminar a função em ${asiPfcgSystem} via RFC...`),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/delete/rfc/confirm', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({ preview_job_id: previewJobId })
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }

            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            await asiPollPfcgDeleteConfirm(jobId, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível concluir a eliminação da função em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível concluir a eliminação da função em ${asiPfcgSystem}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    async function asiPollPfcgDeleteConfirm(jobId, messageId) {
        const startedAt = Date.now();

        asiStopPfcgDeletePolling();
        asiPfcgDeletePollingTimer = setInterval(async () => {
            if (asiPfcgDeletePollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgDeletePolling();
                asiUpdateMessage(messageId, {
                    text: 'A eliminação está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A eliminação está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo antes de repetir a operação.'
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                return;
            }

            asiPfcgDeletePollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/delete/rfc/confirm/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }

                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgDeletePolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível concluir a eliminação da função em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(
                            `Não foi possível concluir a eliminação da função em ${asiPfcgSystem}.`,
                            data.message || ''
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : {};
                const ok = result.ok === true;

                asiUpdateMessage(messageId, {
                    text: ok
                        ? `Função ${result.role} eliminada com sucesso em ${asiPfcgSystem}.`
                        : `Não foi possível concluir a eliminação da função em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgDeleteResultHtml(result),
                    isProcessing: false,
                    wide: true
                });
                asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                asiUpdateComposerState();
                setTimeout(() => {
                    asiPresentConfiguracoesMenu();
                }, 400);
            } catch (error) {
                asiStopPfcgDeletePolling();
                asiUpdateMessage(messageId, {
                    text: `Não foi possível concluir a eliminação da função em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgErrorHtml(`Não foi possível concluir a eliminação da função em ${asiPfcgSystem}.`),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } finally {
                asiPfcgDeletePollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    function asiHandlePfcgDeleteBack() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiStopPfcgDeletePolling();
        asiAppendMessage(asiCreateMessage('user', 'Quero rever os dados da eliminação individual.'));
        asiStartPfcgIndividualDelete();
    }

    async function asiStartZtermIntervalResearch(system) {
        const message = asiCreateMessage('assistant', `A pesquisar intervalo de Condições de Pagamento em ${system} via RFC...`, { isProcessing: true });
        asiAppendMessage(message);

        try {
            const response = await fetch('/api/salsa-it-agent/configuracoes/zterm/interval', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ system: system, prefix: 'Z' })
            });
            if (!response.ok) {
                const errData = await response.json().catch(() => ({}));
                throw new Error(errData.detail || 'Erro na chamada da API de intervalo.');
            }

            const data = await response.json();
            const jobId = data.job_id;

            const startTime = Date.now();
            while (Date.now() - startTime < 30000) {
                await new Promise(r => setTimeout(r, 1000));
                const pollRes = await fetch(`/api/jobs/${jobId}`);
                if (!pollRes.ok) continue;
                const jobData = await pollRes.json();
                if (jobData.state === 'succeeded') {
                    const result = typeof jobData.result === 'string' ? JSON.parse(jobData.result) : (jobData.result || {});
                    const nextCode = result.next_available_code || 'Z031';
                    const lastCode = result.last_used_code || 'Nenhum';
                    const total = result.total_existing || 0;
                    const matched = result.matched_count || 0;

                    const html = `
                        <div style="padding: 12px; background: rgba(59, 130, 246, 0.05); border: 1px solid rgba(59, 130, 246, 0.2); border-radius: 8px;">
                            <h4 style="margin: 0 0 8px 0; color: #3b82f6;">📊 Resultado da Pesquisa de Intervalo (${escapeHtml(system)})</h4>
                            <p style="margin: 4px 0;"><strong>Total de Condições no Sistema:</strong> ${total}</p>
                            <p style="margin: 4px 0;"><strong>Condições com Prefixo Z*:</strong> ${matched}</p>
                            <p style="margin: 4px 0;"><strong>Último Código Z* Usado:</strong> <code>${escapeHtml(lastCode)}</code></p>
                            <p style="margin: 8px 0 4px 0; font-size: 1.05rem; color: #10b981;">
                                ✨ <strong>Próximo Código Disponível:</strong> <span style="background: #10b981; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold;">${escapeHtml(nextCode)}</span>
                            </p>
                        </div>
                    `;

                    asiUpdateMessage(message.id, {
                        text: 'Pesquisa de intervalo de Condições de Pagamento concluída com sucesso.',
                        html: html,
                        isProcessing: false,
                        actions: [
                            { id: `zterm-copy-preset:${nextCode}`, label: `Criar por Cópia (${nextCode})`, icon: 'copy' },
                            { id: 'condicao-pagamento-criar-copia', label: 'Criar por Cópia (Outro)', icon: 'copy' },
                            ASI_MAIN_MENU_ACTION
                        ],
                        selectionGroupKey: 'zterm-interval-result'
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                } else if (jobData.state === 'failed') {
                    throw new Error(jobData.error || 'Falha no job de pesquisa de intervalo.');
                }
            }
            throw new Error('Timeout ao aguardar resposta da pesquisa de intervalo.');
        } catch (err) {
            asiUpdateMessage(message.id, {
                text: 'Falha ao pesquisar intervalo de Condições de Pagamento.',
                html: asiBuildPfcgErrorHtml('Erro na Pesquisa RFC', err.message || 'Erro desconhecido.'),
                isProcessing: false,
                actions: [ASI_MAIN_MENU_ACTION]
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
        }
    }

    async function asiPromptZtermCopyDetails(system, defaultTargetCode = 'Z031') {
        const sourceCode = window.prompt('Informe o Código da Condição de Pagamento de ORIGEM (ex.: 0001 ou Z030):', '0001');
        if (!sourceCode) return;

        const targetCode = window.prompt('Informe o NOVO Código da Condição de Pagamento (ex.: Z031):', defaultTargetCode);
        if (!targetCode) return;

        const targetName = window.prompt('Informe a DESCRIÇÃO da nova Condição (ex.: Pagamento 30 dias):', 'Pagamento 30 dias');
        if (!targetName) return;

        const reqDesc = `${targetCode} - ${targetName}`.substring(0, 60);

        const message = asiCreateMessage('assistant', `A iniciar criação por cópia na OBB8 (${system})...<br>• Origem: <b>${escapeHtml(sourceCode)}</b><br>• Novo Código: <b>${escapeHtml(targetCode)}</b><br>• Nome: <b>${escapeHtml(targetName)}</b><br>• Customizing Request (SE10): <b>${escapeHtml(reqDesc)}</b>`, { isProcessing: true });
        asiAppendMessage(message);

        try {
            const response = await fetch('/api/salsa-it-agent/configuracoes/zterm/copy', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    system: system,
                    zterm_source: sourceCode,
                    zterm_target: targetCode,
                    zterm_name: targetName
                })
            });

            if (!response.ok) {
                const errData = await response.json().catch(() => ({}));
                throw new Error(errData.detail || 'Erro ao iniciar job de cópia.');
            }

            const data = await response.json();
            const jobId = data.job_id;

            const startTime = Date.now();
            while (Date.now() - startTime < 45000) {
                await new Promise(r => setTimeout(r, 1500));
                const pollRes = await fetch(`/api/jobs/${jobId}`);
                if (!pollRes.ok) continue;
                const jobData = await pollRes.json();
                if (jobData.state === 'succeeded') {
                    const result = typeof jobData.result === 'string' ? JSON.parse(jobData.result) : (jobData.result || {});
                    const reqNum = result.request_number || 'N/A';
                    const msgSap = result.message || 'Cópia efetuada com sucesso.';

                    const html = `
                        <div style="padding: 12px; background: rgba(16, 185, 129, 0.08); border: 1px solid rgba(16, 185, 129, 0.3); border-radius: 8px;">
                            <h4 style="margin: 0 0 8px 0; color: #10b981;">✅ Condição de Pagamento Criada com Sucesso</h4>
                            <p style="margin: 4px 0;"><strong>Código Criado:</strong> <code>${escapeHtml(targetCode)}</code></p>
                            <p style="margin: 4px 0;"><strong>Descrição:</strong> ${escapeHtml(targetName)}</p>
                            <p style="margin: 4px 0;"><strong>Copiado de:</strong> <code>${escapeHtml(sourceCode)}</code></p>
                            <p style="margin: 4px 0;"><strong>Customizing Request:</strong> <code style="background: #065f46; color: white; padding: 2px 6px; border-radius: 4px;">${escapeHtml(reqNum)}</code></p>
                            <p style="margin: 4px 0; color: #6b7280; font-style: italic;">Mensagem SAP: ${escapeHtml(msgSap)}</p>
                        </div>
                    `;

                    asiUpdateMessage(message.id, {
                        text: `Condição de Pagamento ${targetCode} criada com sucesso via OBB8 SAP GUI!`,
                        html: html,
                        isProcessing: false,
                        actions: [ASI_MAIN_MENU_ACTION]
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                } else if (jobData.state === 'failed') {
                    throw new Error(jobData.error || 'Falha ao executar cópia via SAP GUI.');
                }
            }
            throw new Error('Timeout ao aguardar conclusão da cópia OBB8.');
        } catch (err) {
            asiUpdateMessage(message.id, {
                text: 'Falha na criação por cópia da Condição de Pagamento.',
                html: asiBuildPfcgErrorHtml('Erro SAP GUI / OBB8', err.message || 'Erro inesperado.'),
                isProcessing: false,
                actions: [ASI_MAIN_MENU_ACTION]
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
        }
    }

    // ── Eliminação em massa: Eliminar Perfil > Pesquisar por Texto > marcar funções > "Eliminar Funções" ──
    function asiStartPfcgBulkDelete() {
        const messageId = asiConversationState.pfcgDeleteBulkResultMessageId;
        const container = messageId ? document.getElementById(`asi-pfcg-bulk-select-${messageId}`) : null;
        const checked = container
            ? Array.from(container.querySelectorAll('input.asi-pfcg-bulk-role-checkbox:checked')).map((el) => el.value)
            : [];

        if (!checked.length) {
            asiAppendMessage(asiCreateMessage('assistant', 'Selecione pelo menos uma função na lista antes de eliminar.'));
            return;
        }

        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        asiAppendMessage(asiCreateMessage('user', `Eliminar Funções (${checked.length} selecionada(s))`));
        asiConversationState = {
            ...asiConversationState,
            pfcgDeleteBulkRoleNames: checked,
            pfcgDeleteBulkTransportMode: '',
            pfcgDeleteBulkTransportRequestNumber: '',
            pfcgDeleteBulkTransportRequestDescription: '',
            isBusy: false
        };
        asiUpdateComposerState();
        asiAskPfcgBulkDeleteTransportMode();
    }

    function asiAskPfcgBulkDeleteTransportMode() {
        asiAppendMessage(asiCreateMessage(
            'assistant',
            `Deseja utilizar ordem de transporte em ${asiPfcgSystem}?`,
            {
                actions: [ASI_PFCG_DELETE_BULK_TRANSPORT_LOCAL_ACTION, ASI_PFCG_DELETE_BULK_TRANSPORT_CREATE_ACTION, ASI_PFCG_DELETE_BULK_TRANSPORT_EXISTING_ACTION],
                actionLevel: 0,
                parentActionId: '',
                selectionGroupKey: '__pfcg_delete_bulk_transport_mode__'
            }
        ));
        asiConversationState = { ...asiConversationState, isBusy: false };
        asiUpdateComposerState();
    }

    function asiSelectPfcgBulkDeleteTransportLocal() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiAppendMessage(asiCreateMessage('user', 'Sem transporte (Local)'));
        asiConversationState = {
            ...asiConversationState,
            pfcgDeleteBulkTransportMode: 'LOCAL',
            pfcgDeleteBulkTransportRequestNumber: '',
            pfcgDeleteBulkTransportRequestDescription: '',
            isBusy: true
        };
        asiUpdateComposerState();
        asiStartPfcgBulkDeletePreview();
    }

    function asiAskPfcgBulkDeleteTransportCreateDescription() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiAppendMessage(asiCreateMessage('user', 'Criar nova Request'));
        asiConversationState = {
            ...asiConversationState,
            awaitingInput: ASI_PFCG_BULK_DELETE_TRANSPORT_CREATE_DESCRIPTION_INPUT,
            isBusy: false
        };
        asiAppendMessage(asiCreateMessage(
            'assistant',
            `Envie a descrição/nome para a nova Request de transporte a criar em ${asiPfcgSystem}:`
        ));
        asiUpdateComposerState();
        const { input } = asiGetElements();
        if (input) input.focus();
    }

    async function asiStartPfcgBulkDeletePreview() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const roleNames = Array.isArray(asiConversationState.pfcgDeleteBulkRoleNames) ? asiConversationState.pfcgDeleteBulkRoleNames : [];

        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        const processingText = `A validar dados para eliminação de ${roleNames.length} função(ões) em ${asiPfcgSystem}...`;
        const processingMessage = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/delete/rfc/bulk/preview', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({
                    role_names: roleNames,
                    system: asiPfcgSystem,
                    transport_mode: String(asiConversationState.pfcgDeleteBulkTransportMode || 'LOCAL').trim().toUpperCase(),
                    request_number: String(asiConversationState.pfcgDeleteBulkTransportRequestNumber || '').trim(),
                    request_description: String(asiConversationState.pfcgDeleteBulkTransportRequestDescription || '').trim()
                })
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }

            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgDeleteBulkPreviewJobId: jobId,
                isBusy: true
            };
            asiUpdateComposerState();
            await asiPollPfcgBulkDeletePreview(jobId, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível preparar a pré-visualização da eliminação em massa em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível preparar a pré-visualização da eliminação em massa em ${asiPfcgSystem}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    async function asiPollPfcgBulkDeletePreview(jobId, messageId) {
        const startedAt = Date.now();

        asiStopPfcgDeletePolling();
        asiPfcgDeletePollingTimer = setInterval(async () => {
            if (asiPfcgDeletePollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgDeletePolling();
                asiUpdateMessage(messageId, {
                    text: 'A validação está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A validação está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo antes de repetir a operação.'
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                return;
            }

            asiPfcgDeletePollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/delete/rfc/bulk/preview/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }

                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgDeletePolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível validar as funções em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(
                            `Não foi possível validar as funções em ${asiPfcgSystem}.`,
                            data.message || ''
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : {};

                if (!result.ok) {
                    asiUpdateMessage(messageId, {
                        text: result.message || `A validação das funções em ${asiPfcgSystem} devolveu erro.`,
                        html: asiBuildPfcgErrorHtml(
                            `Não é possível eliminar as funções em ${asiPfcgSystem}`,
                            result.message || 'Verifique as mensagens de erro antes de prosseguir.'
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                asiUpdateMessage(messageId, {
                    text: `Confirme os dados antes de eliminar as funções em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgBulkDeletePreviewHtml(result),
                    isProcessing: false,
                    wide: true,
                    actions: [ASI_PFCG_DELETE_BULK_BACK_ACTION, ASI_PFCG_DELETE_BULK_CONFIRM_ACTION],
                    actionLevel: 0,
                    parentActionId: '',
                    selectionGroupKey: '__pfcg_delete_bulk_preview__'
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } catch (error) {
                asiStopPfcgDeletePolling();
                asiUpdateMessage(messageId, {
                    text: `Não foi possível validar as funções em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgErrorHtml(`Não foi possível validar as funções em ${asiPfcgSystem}.`),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } finally {
                asiPfcgDeletePollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    async function asiHandlePfcgBulkDeleteConfirm() {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const { input } = asiGetElements();
        const previewJobId = String(asiConversationState.pfcgDeleteBulkPreviewJobId || '').trim();
        if (!previewJobId) {
            asiAppendMessage(asiCreateMessage(
                'assistant',
                'Não foi possível localizar a pré-visualização. Repita a preparação da eliminação em massa.'
            ));
            return;
        }

        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        asiAppendMessage(asiCreateMessage('user', 'Confirmar eliminação'));
        const processingText = `A eliminar as funções em ${asiPfcgSystem} via RFC...`;
        const processingMessage = asiCreateMessage('assistant', processingText, {
            html: asiBuildPfcgGenericProcessingHtml(processingText),
            isProcessing: true
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/salsa-it-agent/pfcg/delete/rfc/bulk/confirm', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify({ preview_job_id: previewJobId })
            });
            const data = await response.json().catch(() => ({}));

            if (!response.ok) {
                throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
            }

            const jobId = data && typeof data.job_id === 'string' ? data.job_id.trim() : '';
            if (!jobId) {
                throw new Error('Resposta do backend sem job_id.');
            }

            await asiPollPfcgBulkDeleteConfirm(jobId, processingMessage.id);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível concluir a eliminação em massa em ${asiPfcgSystem}.`,
                html: asiBuildPfcgErrorHtml(
                    `Não foi possível concluir a eliminação em massa em ${asiPfcgSystem}.`,
                    error.message || ''
                ),
                isProcessing: false
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            if (input) input.focus();
        }
    }

    async function asiPollPfcgBulkDeleteConfirm(jobId, messageId) {
        const startedAt = Date.now();

        asiStopPfcgDeletePolling();
        asiPfcgDeletePollingTimer = setInterval(async () => {
            if (asiPfcgDeletePollingInFlight) return;
            if ((Date.now() - startedAt) >= ASI_PFCG_POLL_TIMEOUT_MS) {
                asiStopPfcgDeletePolling();
                asiUpdateMessage(messageId, {
                    text: 'A eliminação está a demorar mais do que o esperado.',
                    html: asiBuildPfcgErrorHtml(
                        'A eliminação está a demorar mais do que o esperado.',
                        'Verifique se o worker Windows está ativo antes de repetir a operação.'
                    ),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                return;
            }

            asiPfcgDeletePollingInFlight = true;
            try {
                const response = await fetch(`/api/salsa-it-agent/pfcg/delete/rfc/bulk/confirm/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const data = await response.json().catch(() => ({}));

                if (!response.ok) {
                    throw new Error((data && data.detail) || `Erro HTTP ${response.status}`);
                }

                if (data.state === 'pending' || data.state === 'running') {
                    return;
                }

                asiStopPfcgDeletePolling();

                if (data.state === 'failed') {
                    asiUpdateMessage(messageId, {
                        text: `Não foi possível concluir a eliminação em massa em ${asiPfcgSystem}.`,
                        html: asiBuildPfcgErrorHtml(
                            `Não foi possível concluir a eliminação em massa em ${asiPfcgSystem}.`,
                            data.message || ''
                        ),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                const result = data && typeof data.result === 'object' ? data.result : {};

                asiUpdateMessage(messageId, {
                    text: result.message || `Eliminação em massa concluída em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgBulkDeleteResultHtml(result),
                    isProcessing: false,
                    wide: true
                });
                asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                asiUpdateComposerState();
                setTimeout(() => {
                    asiPresentConfiguracoesMenu();
                }, 400);
            } catch (error) {
                asiStopPfcgDeletePolling();
                asiUpdateMessage(messageId, {
                    text: `Não foi possível concluir a eliminação em massa em ${asiPfcgSystem}.`,
                    html: asiBuildPfcgErrorHtml(`Não foi possível concluir a eliminação em massa em ${asiPfcgSystem}.`),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } finally {
                asiPfcgDeletePollingInFlight = false;
            }
        }, ASI_PFCG_POLL_INTERVAL_MS);
    }

    function asiHandlePfcgBulkDeleteBack() {
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }
        asiStopPfcgDeletePolling();
        asiAppendMessage(asiCreateMessage('user', 'Quero rever o modo de transporte da eliminação em massa.'));
        asiAskPfcgBulkDeleteTransportMode();
    }

    function asiHandlePfcgRoleDynamicAction(actionId) {
        if (actionId === 'pfcg-delete-individual-back') {
            asiHandlePfcgDeleteBack();
            return;
        }
        if (actionId === 'pfcg-delete-individual-confirm') {
            asiHandlePfcgDeleteConfirm();
            return;
        }
        if (actionId === 'pfcg-delete-transport-local') {
            asiSelectPfcgDeleteTransportLocal();
            return;
        }
        if (actionId === 'pfcg-delete-transport-create') {
            asiAskPfcgDeleteTransportCreateDescription();
            return;
        }
        if (actionId === 'pfcg-delete-transport-existing') {
            asiStartPfcgTransportSearch();
            return;
        }
        if (actionId === 'pfcg-delete-bulk-start') {
            asiStartPfcgBulkDelete();
            return;
        }
        if (actionId === 'pfcg-delete-bulk-back') {
            asiHandlePfcgBulkDeleteBack();
            return;
        }
        if (actionId === 'pfcg-delete-bulk-confirm') {
            asiHandlePfcgBulkDeleteConfirm();
            return;
        }
        if (actionId === 'pfcg-delete-bulk-transport-local') {
            asiSelectPfcgBulkDeleteTransportLocal();
            return;
        }
        if (actionId === 'pfcg-delete-bulk-transport-create') {
            asiAskPfcgBulkDeleteTransportCreateDescription();
            return;
        }
        if (actionId === 'pfcg-delete-bulk-transport-existing') {
            asiStartPfcgTransportSearch();
            return;
        }
        if (actionId === 'pfcg-role-back') {
            asiHandlePfcgRoleBack();
            return;
        }
        if (actionId === 'pfcg-role-back-to-card') {
            asiHandlePfcgRoleBackToCard();
            return;
        }
        if (actionId === 'pfcg-role-analyze-transactions') {
            asiStartPfcgRoleTransactionsAnalysis();
            return;
        }
        if (actionId === 'pfcg-role-analyze-users') {
            asiStartPfcgRoleUsersAnalysis();
            return;
        }
        if (actionId === 'pfcg-create-individual-back') {
            asiHandlePfcgIndividualBack();
            return;
        }
        if (actionId === 'pfcg-create-individual-confirm') {
            asiHandlePfcgIndividualConfirm();
            return;
        }
        if (actionId === 'pfcg-transport-local') {
            asiSelectPfcgTransportLocal();
            return;
        }
        if (actionId === 'pfcg-transport-create') {
            asiAskPfcgTransportCreateDescription();
            return;
        }
        if (actionId === 'pfcg-transport-existing') {
            asiStartPfcgTransportSearch();
            return;
        }
        if (actionId === 'pfcg-transport-back') {
            asiAskPfcgTransportMode();
            return;
        }
        if (actionId === 'user-create-back') {
            asiHandleUserCreateBack();
            return;
        }
        if (actionId === 'user-create-confirm') {
            asiHandleUserCreateConfirm();
            return;
        }
        if (actionId === 'user-create-mode-individual') {
            asiHandleUserCreateModeIndividual();
            return;
        }
        if (actionId === 'user-create-mode-copy') {
            asiHandleUserCreateModeCopy();
            return;
        }
    }

    async function asiSendMessage(presetText = null, options = {}) {
        const { input, send } = asiGetElements();
        if (!input || !send) return;

        const rawMessage = typeof presetText === 'string' ? String(presetText).trim() : input.value.trim();
        if (!rawMessage) {
            asiUpdateComposerState();
            return;
        }

        input.value = '';
        const awaitingRoleName = asiConversationState.awaitingInput === ASI_PFCG_AWAITING_INPUT;
        const normalizedRoleName = awaitingRoleName ? asiNormalizePfcgRoleName(rawMessage) : rawMessage;
        const isValidRoleName = awaitingRoleName ? asiIsValidPfcgRoleName(normalizedRoleName) : true;
        const displayMessage = awaitingRoleName && isValidRoleName ? normalizedRoleName : rawMessage;

        asiAppendMessage(asiCreateMessage('user', displayMessage));
        asiUpdateComposerState();
        input.focus();

        if (awaitingRoleName) {
            if (!isValidRoleName) {
                asiAppendMessage(asiCreateMessage('assistant', ASI_PFCG_INVALID_MESSAGE));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_AWAITING_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            await asiStartPfcgAnalysis(normalizedRoleName);
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_TCODE_INPUT) {
            const tcode = rawMessage.toUpperCase().trim();
            if (!ASI_PFCG_TCODE_PATTERN.test(tcode)) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    'Código de transação inválido. Use apenas letras, números, "_", "/", "-", "+", "." ou "$" (máx. 40).'
                ));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_PFCG_TCODE_INPUT, isBusy: false };
                asiUpdateComposerState();
                input.focus();
                return;
            }
            await asiStartPfcgTransactionRoles(tcode);
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_AUTHOBJ_INPUT) {
            const authObject = rawMessage.toUpperCase().trim();
            if (!ASI_PFCG_AUTHOBJ_PATTERN.test(authObject)) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    'Objeto de autorização inválido. Use apenas letras, números, "_" ou "/" (máx. 40).'
                ));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_PFCG_AUTHOBJ_INPUT, isBusy: false };
                asiUpdateComposerState();
                input.focus();
                return;
            }
            await asiStartPfcgObjectRoles(authObject);
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_USER_INPUT) {
            const username = rawMessage.toUpperCase().trim();
            if (!ASI_PFCG_USER_PATTERN.test(username)) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    'Utilizador inválido. Use apenas letras, números, "_", "." ou "-" (máx. 12).'
                ));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_PFCG_USER_INPUT, isBusy: false };
                asiUpdateComposerState();
                input.focus();
                return;
            }
            const kind = asiConversationState.pfcgUserKind || 'roles';
            if (kind === 'master' || kind === 'personal') {
                await asiStartUserData(username, kind);
            } else {
                await asiStartPfcgUserRoles(username);
            }
            return;
        }

        if (asiConversationState.awaitingInput === ASI_USER_SEARCH_INPUT_NAME || asiConversationState.awaitingInput === ASI_USER_SEARCH_INPUT) {
            const query = rawMessage.replace(/["'%_\\]/g, '').trim();
            if (query.length < 2) {
                asiAppendMessage(asiCreateMessage('assistant', 'Indique pelo menos 2 caracteres do nome.'));
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                input.focus();
                return;
            }
            await asiStartUserSearch(query, 'name');
            return;
        }

        if (asiConversationState.awaitingInput === ASI_USER_SEARCH_INPUT_EMAIL) {
            const query = rawMessage.replace(/['"\\]/g, '').trim();
            if (query.length < 3 || query.indexOf('@') === -1) {
                asiAppendMessage(asiCreateMessage('assistant', 'Indique um email válido (ex.: nome@salsajeans.com).'));
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                input.focus();
                return;
            }
            await asiStartUserSearch(query, 'email');
            return;
        }

        if (asiConversationState.awaitingInput === ASI_USER_SEARCH_INPUT_DIRECT) {
            const u = rawMessage.toUpperCase().trim();
            if (!ASI_PFCG_USER_PATTERN.test(u)) {
                asiAppendMessage(asiCreateMessage('assistant', 'Utilizador inválido. Letras, números, "_", "." ou "-" (máx. 12).'));
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            const targetAction = asiConversationState.userSearchTargetAction || 'user-individual-password';
            await asiExecuteUserTargetAction(targetAction, u);
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_ROLE_SEARCH_INPUT) {
            const pattern = rawMessage.replace(/["'%\\]/g, '').trim().toUpperCase();
            if (pattern.replace(/\*/g, '').length < 2) {
                asiAppendMessage(asiCreateMessage('assistant', 'Indique pelo menos 2 caracteres fora dos curingas (*).'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_PFCG_ROLE_SEARCH_INPUT, isBusy: false };
                asiUpdateComposerState();
                input.focus();
                return;
            }
            await asiStartPfcgRoleSearch(pattern);
            return;
        }

        if (asiConversationState.awaitingInput === ASI_CUA_ADD_USER_INPUT) {
            const u = rawMessage.toUpperCase().trim();
            if (!ASI_PFCG_USER_PATTERN.test(u)) {
                asiAppendMessage(asiCreateMessage('assistant', 'Utilizador inválido. Letras, números, "_", "." ou "-" (máx. 12).'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_CUA_ADD_USER_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            asiConversationState = { ...asiConversationState, awaitingInput: ASI_CUA_ADD_ROLE_INPUT, cuaAdd: { ...(asiConversationState.cuaAdd || {}), username: u } };
            asiAppendMessage(asiCreateMessage('assistant', 'Qual é a função (AGR_NAME)?'));
            asiUpdateComposerState(); input.focus(); return;
        }
        if (asiConversationState.awaitingInput === ASI_CUA_ADD_ROLE_INPUT) {
            const r = rawMessage.toUpperCase().trim();
            if (!ASI_PFCG_ROLE_PATTERN.test(r)) {
                asiAppendMessage(asiCreateMessage('assistant', ASI_PFCG_INVALID_MESSAGE));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_CUA_ADD_ROLE_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            asiConversationState = { ...asiConversationState, awaitingInput: ASI_CUA_ADD_SUB_INPUT, cuaAdd: { ...(asiConversationState.cuaAdd || {}), agr_name: r } };
            asiAppendMessage(asiCreateMessage('assistant', 'Qual é o subsistema (SUBSYSTEM na SU10, ex.: S4DCLNT100)?'));
            asiUpdateComposerState(); input.focus(); return;
        }
        if (asiConversationState.awaitingInput === ASI_CUA_ADD_SUB_INPUT) {
            const sub = rawMessage.toUpperCase().trim();
            if (sub.length < 3) {
                asiAppendMessage(asiCreateMessage('assistant', 'Indique um subsistema válido (ex.: S4DCLNT100).'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_CUA_ADD_SUB_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            const cua = { ...(asiConversationState.cuaAdd || {}), subsystem: sub };
            await asiStartCuaAdicionarIndividual(cua.username, cua.agr_name, cua.subsystem);
            return;
        }

        if (asiConversationState.awaitingInput === ASI_CUA_RM_USER_INPUT) {
            const u = rawMessage.toUpperCase().trim();
            if (!ASI_PFCG_USER_PATTERN.test(u)) {
                asiAppendMessage(asiCreateMessage('assistant', 'Utilizador inválido. Letras, números, "_", "." ou "-" (máx. 12).'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_CUA_RM_USER_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            await asiStartCuaRemoveList(u);
            return;
        }
        if (asiConversationState.awaitingInput === ASI_CUA_RM_ROLE_INPUT) {
            const r = rawMessage.toUpperCase().trim();
            if (!ASI_PFCG_ROLE_PATTERN.test(r)) {
                asiAppendMessage(asiCreateMessage('assistant', ASI_PFCG_INVALID_MESSAGE));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_CUA_RM_ROLE_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            asiConversationState = { ...asiConversationState, awaitingInput: ASI_CUA_RM_SUB_INPUT, cuaRm: { ...(asiConversationState.cuaRm || {}), agr_name: r } };
            asiAppendMessage(asiCreateMessage('assistant', 'Qual é o subsistema (SUBSYSTEM na SU10, ex.: S4DCLNT100)?'));
            asiUpdateComposerState(); input.focus(); return;
        }
        if (asiConversationState.awaitingInput === ASI_CUA_RM_SUB_INPUT) {
            const sub = rawMessage.toUpperCase().trim();
            if (sub.length < 3) {
                asiAppendMessage(asiCreateMessage('assistant', 'Indique um subsistema válido (ex.: S4DCLNT100).'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_CUA_RM_SUB_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            const rm = { ...(asiConversationState.cuaRm || {}), subsystem: sub };
            await asiStartCuaRemoverIndividual(rm.username, rm.agr_name, rm.subsystem);
            return;
        }
        if (asiConversationState.awaitingInput === ASI_USER_PASSWORD_CHANGE_USER_INPUT) {
            const u = rawMessage.toUpperCase().trim();
            if (!ASI_PFCG_USER_PATTERN.test(u)) {
                asiAppendMessage(asiCreateMessage('assistant', 'Utilizador inválido. Letras, números, "_", "." ou "-" (máx. 12).'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_USER_PASSWORD_CHANGE_USER_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            await asiStartUserPasswordChange(u);
            return;
        }
        if (asiConversationState.awaitingInput === ASI_USER_UNLOCK_USER_INPUT) {
            const u = rawMessage.toUpperCase().trim();
            if (!ASI_PFCG_USER_PATTERN.test(u)) {
                asiAppendMessage(asiCreateMessage('assistant', 'Utilizador inválido. Letras, números, "_", "." ou "-" (máx. 12).'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_USER_UNLOCK_USER_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            await asiStartUserUnlock(u);
            return;
        }
        if (asiConversationState.awaitingInput === ASI_PROJETO_PERFIL_UTILIZADOR_INPUT) {
            const u = rawMessage.toUpperCase().trim();
            if (!u) {
                asiAppendMessage(asiCreateMessage('assistant', 'Por favor, indique um ID de utilizador válido (ex.: JDOE).'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_PROJETO_PERFIL_UTILIZADOR_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            await asiStartProjetoPerfilJob('utilizador', `Auditoria de Utilizador: ${u}`, { username: u });
            return;
        }
        if (asiConversationState.awaitingInput === ASI_PROJETO_PERFIL_PESQUISA_TCODE_INPUT) {
            const parts = rawMessage.toUpperCase().trim().split(/\s+/);
            const tc = parts[0] || '';
            const u = parts.length > 1 ? parts[1] : '';
            if (!tc) {
                asiAppendMessage(asiCreateMessage('assistant', 'Por favor, indique um código de transação (ex.: ME23N).'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_PROJETO_PERFIL_PESQUISA_TCODE_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            if (u) {
                await asiStartProjetoPerfilJob('pesquisa', `Pesquisa e Atribuição: ${tc} -> ${u}`, { tcode: tc, username: u, subacao: 'atribuir' });
                return;
            }
            asiConversationState = {
                ...asiConversationState,
                projetoPerfilPendingTcode: tc
            };
            await asiStartProjetoPerfilJob('pesquisa', `Pesquisa da Transação: ${tc}`, { tcode: tc, subacao: 'pesquisar' });
            return;
        }
        if (asiConversationState.awaitingInput === ASI_PROJETO_PERFIL_PESQUISA_USER_INPUT) {
            const val = rawMessage.toUpperCase().trim();
            if (val === 'NAO' || val === 'NÃO' || val === 'CANCELAR' || val === 'VOLTAR' || val === 'SAIR') {
                asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: false, projetoPerfilPendingTcode: '' };
                asiAppendMessage(asiCreateMessage('assistant', 'Operação de atribuição cancelada.'));
                asiUpdateComposerState();
                return;
            }
            const tc = asiConversationState.projetoPerfilPendingTcode;
            await asiStartProjetoPerfilJob('pesquisa', `Atribuição da Transação: ${tc} -> ${val}`, { tcode: tc, username: val, subacao: 'atribuir' });
            return;
        }
        if (asiConversationState.awaitingInput === ASI_PROJETO_PERFIL_DEPTO_INPUT) {
            const val = rawMessage.trim();
            if (val.toUpperCase() === 'LISTAR') {
                await asiStartProjetoPerfilJob('departamento', 'Departamentos do Projeto Perfil', { subacao: 'listar' });
                return;
            }
            await asiStartProjetoPerfilJob('departamento', `Análise de Departamento: ${val}`, { departamento: val, subacao: 'analisar' });
            return;
        }
        if (asiConversationState.awaitingInput === ASI_PROJETO_PERFIL_SU53_USER_INPUT) {
            const u = rawMessage.toUpperCase().trim();
            if (!u || u === '*' || u === 'TODOS') {
                await asiStartProjetoPerfilJob('su53', `Diagnóstico SU53 Geral (${asiProjetoPerfilSu53Env})`, { username: '*', environment: asiProjetoPerfilSu53Env });
                return;
            }
            await asiStartProjetoPerfilJob('su53', `Diagnóstico SU53 (${asiProjetoPerfilSu53Env}): ${u}`, { username: u, environment: asiProjetoPerfilSu53Env });
            return;
        }
        if (asiConversationState.awaitingInput === ASI_PROJETO_PERFIL_SU53_DEPTO_INPUT) {
            const dep = rawMessage.trim();
            asiProjetoPerfilDeptoForSu53 = false;
            if (!dep) {
                asiAppendMessage(asiCreateMessage('assistant', 'Por favor, indique o nome ou número do departamento para diagnóstico SU53.'));
                return;
            }
            await asiStartProjetoPerfilJob('su53', `Diagnóstico SU53 (${asiProjetoPerfilSu53Env}) — ${dep}`, { departamento: dep, environment: asiProjetoPerfilSu53Env });
            return;
        }
        if (asiConversationState.awaitingInput === ASI_CONFIG_SU53_USER_INPUT) {
            const u = rawMessage.toUpperCase().trim();
            const target = (!u || u === '*' || u === 'TODOS') ? '*' : u;
            await asiStartConfigSu53Job(target, asiConfigSu53Env);
            return;
        }
        if (asiConversationState.awaitingInput === ASI_USER_CREATE_PERNR_INPUT) {
            const pernr = rawMessage.replace(/\D/g, '');
            if (!pernr || pernr.length > 8) {
                asiAppendMessage(asiCreateMessage('assistant', 'Número de colaborador inválido. Indique apenas dígitos (máx. 8).'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_USER_CREATE_PERNR_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: false };
            asiUpdateComposerState();
            await asiStartUserCreateHrLookup(pernr);
            return;
        }
        if (asiConversationState.awaitingInput === ASI_USER_CREATE_ROLES_INPUT) {
            const raw = rawMessage.trim();
            let roles = [];
            if (raw !== '-') {
                roles = raw.split(',').map((r) => r.trim().toUpperCase()).filter(Boolean);
                const invalid = roles.find((r) => !ASI_PFCG_ROLE_PATTERN.test(r));
                if (!roles.length || invalid) {
                    asiAppendMessage(asiCreateMessage('assistant', ASI_PFCG_INVALID_MESSAGE));
                    asiConversationState = { ...asiConversationState, awaitingInput: ASI_USER_CREATE_ROLES_INPUT, isBusy: false };
                    asiUpdateComposerState(); input.focus(); return;
                }
            }
            asiConversationState = {
                ...asiConversationState,
                userCreateRoles: roles,
                awaitingInput: '',
                isBusy: false
            };
            asiUpdateComposerState();
            await asiStartUserCreatePreview();
            return;
        }
        if (asiConversationState.awaitingInput === ASI_USER_CREATE_COPY_USER_INPUT) {
            const copyUsername = rawMessage.toUpperCase().trim();
            if (!ASI_PFCG_USER_PATTERN.test(copyUsername)) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    'Utilizador inválido. Use apenas letras, números, "_", "." ou "-" (máx. 12).'
                ));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_USER_CREATE_COPY_USER_INPUT, isBusy: false };
                asiUpdateComposerState(); input.focus(); return;
            }
            asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: false };
            asiUpdateComposerState();
            await asiStartUserCreateCopyRoles(copyUsername);
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_DELETE_ROLE_NAME_INPUT) {
            const normalizedRoleName = asiNormalizePfcgRoleName(rawMessage);
            if (!normalizedRoleName) {
                asiAppendMessage(asiCreateMessage('assistant', 'Envie o nome da função que vamos eliminar'));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_DELETE_ROLE_NAME_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            if (normalizedRoleName.length > 30) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    `O nome do Perfil de Autorização não pode ultrapassar o tamanho máximo de 30 caracteres (tem ${normalizedRoleName.length} caracteres).\nPor favor, corrija o nome e envie novamente.`
                ));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_DELETE_ROLE_NAME_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            if (!asiIsValidPfcgRoleName(normalizedRoleName)) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    'O nome do Perfil de Autorização contém caracteres inválidos.\nUtilize apenas letras, números, "_", "-", "/" ou ":".\nPor favor, corrija o nome e envie novamente.'
                ));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_DELETE_ROLE_NAME_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgDeleteRoleName: normalizedRoleName,
                awaitingInput: '',
                isBusy: false
            };
            asiUpdateComposerState();
            asiAskPfcgDeleteTransportMode();
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_DELETE_TRANSPORT_CREATE_DESCRIPTION_INPUT) {
            const requestDescription = rawMessage.trim();
            if (!requestDescription) {
                asiAppendMessage(asiCreateMessage('assistant', 'Informe uma descrição válida para a nova Request de transporte.'));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_DELETE_TRANSPORT_CREATE_DESCRIPTION_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgDeleteTransportMode: 'CREATE_REQUEST',
                pfcgDeleteTransportRequestDescription: requestDescription,
                pfcgDeleteTransportRequestNumber: '',
                awaitingInput: '',
                isBusy: true
            };
            asiUpdateComposerState();
            await asiStartPfcgDeletePreview();
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_BULK_DELETE_TRANSPORT_CREATE_DESCRIPTION_INPUT) {
            const requestDescription = rawMessage.trim();
            if (!requestDescription) {
                asiAppendMessage(asiCreateMessage('assistant', 'Informe uma descrição válida para a nova Request de transporte.'));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_BULK_DELETE_TRANSPORT_CREATE_DESCRIPTION_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgDeleteBulkTransportMode: 'CREATE_REQUEST',
                pfcgDeleteBulkTransportRequestDescription: requestDescription,
                pfcgDeleteBulkTransportRequestNumber: '',
                awaitingInput: '',
                isBusy: true
            };
            asiUpdateComposerState();
            await asiStartPfcgBulkDeletePreview();
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_INDIVIDUAL_ROLE_NAME_INPUT) {
            const normalizedRoleName = asiNormalizePfcgRoleName(rawMessage);
            if (!normalizedRoleName) {
                asiAppendMessage(asiCreateMessage('assistant', 'Envie o Nome da Função Simples que vamos criar'));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_INDIVIDUAL_ROLE_NAME_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            if (normalizedRoleName.length > 30) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    `O nome do Perfil de Autorização não pode ultrapassar o tamanho máximo de 30 caracteres (tem ${normalizedRoleName.length} caracteres).\nPor favor, corrija o nome e envie novamente.`
                ));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_INDIVIDUAL_ROLE_NAME_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            if (!asiIsValidPfcgRoleName(normalizedRoleName)) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    'O nome do Perfil de Autorização contém caracteres inválidos.\nUtilize apenas letras, números, "_", "-", "/" ou ":".\nPor favor, corrija o nome e envie novamente.'
                ));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_INDIVIDUAL_ROLE_NAME_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            await asiCheckPfcgRoleExistsForCreate(normalizedRoleName);
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_INDIVIDUAL_DESCRIPTION_INPUT) {
            const description = rawMessage.trim();
            if (!description) {
                asiAppendMessage(asiCreateMessage('assistant', 'Informe uma descrição válida para o Perfil de Autorização.'));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_INDIVIDUAL_DESCRIPTION_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            if (description.length > 80) {
                asiAppendMessage(asiCreateMessage(
                    'assistant',
                    `A descrição não pode ultrapassar o tamanho máximo de 80 caracteres (tem ${description.length} caracteres).\nPor favor, corrija e envie novamente.`
                ));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_INDIVIDUAL_DESCRIPTION_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgCreateDescription: description,
                awaitingInput: ASI_PFCG_INDIVIDUAL_TCODES_INPUT,
                isBusy: false
            };
            asiAppendMessage(asiCreateMessage(
                'assistant',
                'Quais as transações a atribuir à função? Se for mais de uma transação, separe por vírgula (ex.: FB01, VL03N).'
            ));
            asiUpdateComposerState();
            input.focus();
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_INDIVIDUAL_TCODES_INPUT) {
            const tcodes = asiNormalizePfcgTcodes(rawMessage);
            if (tcodes.length === 0) {
                asiAppendMessage(asiCreateMessage('assistant', 'Informe pelo menos uma transação válida. Se for mais de uma transação, separe por vírgula (ex.: FB01, VL03N).'));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_INDIVIDUAL_TCODES_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgCreateTcodes: tcodes,
                awaitingInput: '',
                isBusy: false
            };
            asiUpdateComposerState();
            asiAskPfcgTransportMode();
            return;
        }

        if (asiConversationState.awaitingInput === ASI_PFCG_TRANSPORT_CREATE_DESCRIPTION_INPUT) {
            const requestDescription = rawMessage.trim();
            if (!requestDescription) {
                asiAppendMessage(asiCreateMessage('assistant', 'Informe uma descrição válida para a nova Request de transporte.'));
                asiConversationState = {
                    ...asiConversationState,
                    awaitingInput: ASI_PFCG_TRANSPORT_CREATE_DESCRIPTION_INPUT,
                    isBusy: false
                };
                asiUpdateComposerState();
                input.focus();
                return;
            }

            asiConversationState = {
                ...asiConversationState,
                pfcgCreateTransportMode: 'CREATE_REQUEST',
                pfcgCreateTransportRequestDescription: requestDescription,
                pfcgCreateTransportRequestNumber: '',
                awaitingInput: '',
                isBusy: true
            };
            asiUpdateComposerState();
            await asiStartPfcgIndividualPreview();
            return;
        }

        if (asiConversationState.awaitingInput === ASI_OBYC_ANALYSIS_TABLE_INPUT) {
            const table = rawMessage.trim().toUpperCase();
            if (!table) {
                asiAppendMessage(asiCreateMessage('assistant', 'Indique um nome de tabela válido, por exemplo T030.'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_OBYC_ANALYSIS_TABLE_INPUT, isBusy: false };
                asiUpdateComposerState();
                input.focus();
                return;
            }
            asiObycAnalysisTable = table;
            asiConfigContext = 'perfil';
            asiObycMode = 'configurar';
            asiPresentObycFiltersPrompt(table);
            return;
        }

        if (asiConversationState.awaitingInput === ASI_OBYC_ANALYSIS_FILTERS_INPUT) {
            const table = asiObycAnalysisTable || 'T030';
            const filters = asiParseObycFilters(rawMessage, table);
            if (filters.length === 0) {
                const positionalHint = table === 'T030'
                    ? ` Ou cole os ${ASI_OBYC_T030_POSITIONAL_FIELDS.length} valores por ordem (${ASI_OBYC_T030_POSITIONAL_FIELDS.join('/')}), separados por espaço/tab, como copiado do Excel/SAP.`
                    : '';
                asiAppendMessage(asiCreateMessage('assistant', `Não foram indicadas chaves válidas. Use o formato CAMPO=VALOR; CAMPO2=VALOR2 para consultar ${table}.${positionalHint}`));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_OBYC_ANALYSIS_FILTERS_INPUT, isBusy: false };
                asiUpdateComposerState();
                input.focus();
                return;
            }
            asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: true };
            asiUpdateComposerState();
            await asiStartObycAnalysis(table, filters);
            return;
        }

        if (options.skipAssistantReply) return;

        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
        }

        const assistantReplyText = options.assistantText || asiMockReply();
        const assistantReplyActions = Array.isArray(options.assistantActions) ? options.assistantActions : [];
        const assistantActionLevel = Number(options.assistantActionLevel || 0);
        const assistantParentActionId = options.assistantParentActionId || '';
        const assistantSelectionGroupKey = options.assistantSelectionGroupKey || (assistantParentActionId || '__root__');

        asiChatMockTimer = setTimeout(() => {
            asiAppendMessage(
                asiCreateMessage('assistant', assistantReplyText, {
                    actions: assistantReplyActions,
                    actionLevel: assistantActionLevel,
                    parentActionId: assistantParentActionId,
                    selectionGroupKey: assistantSelectionGroupKey
                })
            );
            asiChatMockTimer = null;
        }, 420);
    }

    function asiSendQuickMessage(prompt, options = {}) {
        asiSendMessage(prompt, options);
    }

    function asiIsFiDefaultQuickAction(action) {
        const processo = String(action && action.processo ? action.processo : '').trim().toLowerCase();
        const subprocesso = String(action && action.subprocesso ? action.subprocesso : '').trim().toLowerCase();
        const mode = String(action && action.mode ? action.mode : '').trim().toLowerCase();
        const environment = String(action && action.environment ? action.environment : '').trim().toUpperCase();
        const workflow = String(action && action.workflow ? action.workflow : '').trim().toLowerCase();

        return (
            mode === 'default' &&
            environment === 'QAD' &&
            workflow !== 'f110_default_document' &&
            processo === 'testes unitários' &&
            subprocesso.includes('criar documento fi')
        );
    }

    function asiExtractJobStatusText(job) {
        const rawStatus = String(job && job.status ? job.status : '').trim();
        if (!rawStatus) return '';
        try {
            const parsed = JSON.parse(rawStatus);
            if (parsed && typeof parsed === 'object') {
                return String(parsed.message || parsed.status || rawStatus).trim();
            }
        } catch (_) {
            // Texto simples.
        }
        return rawStatus;
    }

    async function asiPollGenericJob(jobId, messageId, successTitle, failureTitle) {
        const startedAt = Date.now();
        const timeoutMs = 120000;
        const pollIntervalMs = 2000;

        const pollTimer = setInterval(async () => {
            if ((Date.now() - startedAt) >= timeoutMs) {
                clearInterval(pollTimer);
                asiUpdateMessage(messageId, {
                    text: failureTitle,
                    html: escapeHtml(failureTitle),
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
                return;
            }

            try {
                const response = await fetch(`/api/jobs/${encodeURIComponent(jobId)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                });
                const job = await response.json().catch(() => ({}));
                if (!response.ok) {
                    throw new Error((job && job.detail) || `Erro HTTP ${response.status}`);
                }

                const state = String(job.state || '').trim().toLowerCase();
                if (state === 'pending' || state === 'running') {
                    return;
                }

                clearInterval(pollTimer);

                if (state === 'failed') {
                    const failDetail = String(job.status || job.log || '').trim();
                    const failText = failDetail
                        ? `${failureTitle}\n${failDetail}`
                        : failureTitle;
                    asiUpdateMessage(messageId, {
                        text: failText,
                        html: failDetail
                            ? `${escapeHtml(failureTitle)}<br><span style="color: var(--danger);">${escapeHtml(failDetail).replace(/\n/g, '<br>')}</span>`
                            : escapeHtml(failureTitle),
                        isProcessing: false
                    });
                    asiConversationState = { ...asiConversationState, isBusy: false };
                    asiUpdateComposerState();
                    return;
                }

                const jobStatusText = asiExtractJobStatusText(job);
                const successText = jobStatusText
                    ? `${successTitle}\n${jobStatusText}`
                    : successTitle;
                asiUpdateMessage(messageId, {
                    text: successText,
                    html: jobStatusText
                        ? `${escapeHtml(successTitle)}<br><span style="color: var(--text-secondary);">${escapeHtml(jobStatusText).replace(/\n/g, '<br>')}</span>`
                        : escapeHtml(successTitle),
                    isProcessing: false,
                    wide: true
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            } catch (error) {
                clearInterval(pollTimer);
                const failText = `${failureTitle}\n${error.message || 'Falha desconhecida.'}`;
                asiUpdateMessage(messageId, {
                    text: failText,
                    html: `${escapeHtml(failureTitle)}<br><span style="color: var(--danger);">${escapeHtml(error.message || 'Falha desconhecida.').replace(/\n/g, '<br>')}</span>`,
                    isProcessing: false
                });
                asiConversationState = { ...asiConversationState, isBusy: false };
                asiUpdateComposerState();
            }
        }, pollIntervalMs);
    }

    // asiStartFiDefaultJob: definicao unica mais abaixo, com assinatura
    // (action, options = {}). A copia anterior, que estava aqui e era codigo
    // morto (sombreada pela definicao seguinte), foi removida na Fase 1.

    function asiGetFiActionContext(action) {
        const actionId = String(action?.id || '').toLowerCase();
        const environment = String(
            action?.environment
            || (actionId.includes('-dev-') ? 'DEV' : '')
            || (actionId.includes('-prd-') ? 'PRD' : '')
            || (actionId.includes('-qad-') ? 'QAD' : 'QAD')
        ).trim().toUpperCase();
        const branch = asiNormalizeFiBranch(
            action?.branch
            || (actionId.includes('fornecedor') ? 'fornecedor' : actionId.includes('razao') ? 'razao' : 'cliente')
        );
        return { environment, branch };
    }

    function asiBuildFiDefaultPayload(action) {
        const { environment, branch } = asiGetFiActionContext(action);
        const defaults = FI_DEFAULTS || {};
        const common = defaults.common || {};
        const branchDefaults = (defaults.branches || {})[branch] || {};
        const payload = {
            environment,
            branch,
            payload: {
                environment,
                branch,
                data_mode: 'default',
                company_code: common.company_code || '',
                posting_date: common.posting_date || '',
                document_date: common.document_date || '',
                currency: common.currency || 'EUR',
                header_text: common.header_text || '',
                reference: '',
                username: '',
                amount: common.amount || '',
                tax_code: common.tax_code || '',
                tax_amount: common.tax_amount || '0',
                tax_rate: common.tax_rate || '',
                tax_gl_account: common.tax_gl_account || '',
                item_text: common.item_text || common.header_text || '',
                customer_account: '',
                revenue_gl_account: '',
                vendor_account: '',
                expense_gl_account: '',
                debit_gl_account: '',
                credit_gl_account: '',
                tax_direction: common.tax_direction || 'credit',
            }
        };

        if (branch === 'cliente') {
            payload.payload.customer_account = branchDefaults.account || '';
            payload.payload.revenue_gl_account = branchDefaults.counterparty || '';
        } else if (branch === 'fornecedor') {
            payload.payload.vendor_account = branchDefaults.account || '';
            payload.payload.expense_gl_account = branchDefaults.counterparty || '';
        } else if (branch === 'razao') {
            payload.payload.debit_gl_account = branchDefaults.debit_gl_account || '';
            payload.payload.credit_gl_account = branchDefaults.credit_gl_account || '';
        }

        return payload;
    }

    function asiGetF110ProposalConfig(action, fiPayload, documentNumber) {
        const { environment, branch } = asiGetFiActionContext(action);
        const defaults = FI_DEFAULTS || {};
        const common = defaults.common || {};
        const branchDefaults = (defaults.branches || {})[branch] || {};
        const payloadRoot = fiPayload && typeof fiPayload.payload === 'object' ? fiPayload.payload : {};
        const companyCode = String(payloadRoot.company_code || common.company_code || '').trim().toUpperCase();
        const postingDate = String(payloadRoot.posting_date || common.posting_date || payloadRoot.document_date || common.document_date || '').trim();
        const paymentMethod = String(
            branchDefaults.payment_method
            || common.payment_method
            || (branch === 'cliente' ? 'Q' : branch === 'fornecedor' ? 'S' : '')
            || ''
        ).trim().toUpperCase();
        const accountNumber = branch === 'cliente'
            ? String(branchDefaults.account || payloadRoot.customer_account || '').trim().toUpperCase()
            : branch === 'fornecedor'
                ? String(branchDefaults.account || payloadRoot.vendor_account || '').trim().toUpperCase()
                : '';

        return {
            environment,
            branch,
            branchLabel: branch === 'fornecedor' ? 'Fornecedor' : branch === 'razao' ? 'Razão' : 'Cliente',
            operationType: branch === 'fornecedor'
                ? 'pagamento'
                : branch === 'cliente'
                    ? 'cobranca'
                    : '',
            payload: {
                environment,
                company_code: companyCode,
                payment_method: paymentMethod,
                account_number: accountNumber,
                posting_date: postingDate,
                next_due_date: '',
                document_number: String(documentNumber || '').trim(),
            }
        };
    }

    function asiBuildF110CompactDocumentHtml(documentNumber) {
        return `
            <div class="asi-f110-chain-summary">
                <span class="asi-f110-chain-summary-label">Documento</span>
                <span class="asi-f110-chain-summary-value">✓ ${escapeHtml(String(documentNumber || ''))}</span>
            </div>
        `;
    }

    function asiStringifyForLog(value) {
        if (value === null || value === undefined) return '';
        if (typeof value === 'string') return value;
        if (typeof value === 'number' || typeof value === 'boolean') return String(value);
        try {
            return JSON.stringify(value);
        } catch {
            return String(value);
        }
    }

    function asiNormalizeErrorText(error, fallback = 'Falha desconhecida.') {
        if (typeof error === 'string') {
            const text = error.trim();
            return text || fallback;
        }

        if (error && typeof error === 'object') {
            const candidates = [
                error.message,
                error.detail,
                error.error,
                error.reason,
                error.title,
            ];

            for (const candidate of candidates) {
                const text = asiStringifyForLog(candidate).trim();
                if (text && text !== '[object Object]') {
                    return text;
                }
            }

            const objectText = asiStringifyForLog(error).trim();
            if (objectText && objectText !== '[object Object]') {
                return objectText;
            }
        }

        const fallbackText = asiStringifyForLog(error).trim();
        return fallbackText && fallbackText !== '[object Object]' ? fallbackText : fallback;
    }

    function asiLogF110ProposalIssue(environment, branchLabel, missingFields, payload) {
        const normalizedFields = Array.isArray(missingFields) ? missingFields.filter(Boolean) : [];
        const payloadSnapshot = {
            environment: payload?.environment || '',
            company_code: payload?.company_code || '',
            payment_method: payload?.payment_method || '',
            account_number: payload?.account_number || '',
            posting_date: payload?.posting_date || '',
            next_due_date: payload?.next_due_date || '',
            document_number: payload?.document_number || '',
        };

        console.warn('[ASI][F110] Proposta bloqueada por configuração em falta.', {
            environment: environment || '',
            branch: branchLabel || '',
            missingFields: normalizedFields,
            payload: payloadSnapshot,
        });
    }

    function asiBuildF110ProposalCompactHtml(result, documentNumber) {
        const runId = String(result?.run_id || '').trim();
        const runDate = String(result?.run_date || '').trim();
        const displayDate = runDate && /^\d{8}$/.test(runDate)
            ? `${runDate.slice(6, 8)}${runDate.slice(4, 6)}${runDate.slice(0, 4)}`
            : runDate;
        const summary = `Proposta F110 ${displayDate || '-'}${runId ? `/${runId}` : ''}`;

        return `
            <div class="asi-f110-proposal-summary">
                <div class="asi-f110-proposal-title">${escapeHtml(summary)}</div>
            </div>
        `;
    }

    function asiFormatF110ShortLabel(result) {
        const runId = String(result?.run_id || '').trim();
        const runDate = String(result?.run_date || '').trim();
        const displayDate = runDate && /^\d{8}$/.test(runDate)
            ? `${runDate.slice(6, 8)}${runDate.slice(4, 6)}${runDate.slice(0, 4)}`
            : runDate;
        return `Proposta F110 ${displayDate || '-'}${runId ? `/${runId}` : ''}`;
    }

    function asiStartF110DefaultWorkflow(action) {
        return asiStartFiDefaultJob(action, {
            chainF110Proposal: true,
            returnActionId: 'testes-unitarios'
        });
    }

    async function asiStartFiDefaultJob(action, options = {}) {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        if (asiChatMockTimer) {
            clearTimeout(asiChatMockTimer);
            asiChatMockTimer = null;
        }

        const { environment, branch } = asiGetFiActionContext(action);
        const workflow = String(action && action.workflow ? action.workflow : '').trim().toLowerCase();
        const isF110DefaultWorkflow = workflow === 'f110_default_document';
        const chainF110Proposal = Boolean(options.chainF110Proposal && isF110DefaultWorkflow);
        const returnActionId = options.returnActionId || 'testes-unitarios';
        const branchLabel = branch === 'cliente' ? 'Cliente' : branch === 'fornecedor' ? 'Fornecedor' : 'Razão';
        const userPrompt = action?.prompt || 'Usar informações Default.';
        asiAppendMessage(asiCreateMessage('user', userPrompt));

        const processingLabel = isF110DefaultWorkflow
            ? `A criar o documento FI de apoio à Execução F110 em ${environment} com os dados Default...`
            : `A criar o documento FI padrão de ${branchLabel} em ${environment} via RFC com os dados Default...`;
        const fiPayload = asiBuildFiDefaultPayload(action);
        const processingMessage = asiCreateMessage('assistant', processingLabel, {
            belowBubbleHtml: asiBuildThinkingIndicatorHtml(),
            isProcessing: true,
        });
        asiAppendMessage(processingMessage);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();

        try {
            const response = await fetch('/api/fi/default-document', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(fiPayload),
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok || data.ok === false || data.status === 'ERRO') {
                throw new Error(data.message || data.detail || `Falha HTTP ${response.status}`);
            }

            const documentNumber = String(data.document_number || '').trim();
            asiConversationState = {
                ...asiConversationState,
                isBusy: false,
                selectedFiEnvironment: environment,
                selectedFiBranch: branch,
                selectedFiWorkflow: workflow,
                lastFiDocumentNumber: documentNumber,
                lastFiDocumentEnvironment: environment,
                lastFiDocumentBranch: branch,
                lastFiDocumentWorkflow: isF110DefaultWorkflow ? 'f110_default_document' : 'fi_default',
            };
            if (chainF110Proposal) {
                asiUpdateMessage(processingMessage.id, {
                    text: documentNumber
                        ? `Documento ${documentNumber}`
                        : 'Documento FI criado.',
                    html: asiBuildF110CompactDocumentHtml(documentNumber),
                    belowBubbleHtml: '',
                    isProcessing: false,
                    wide: false,
                    bubbleClassName: 'asi-f110-chain-document-bubble',
                });
                asiUpdateComposerState();
                await asiStartF110ProposalWorkflow(action, fiPayload, documentNumber, returnActionId);
                return;
            }
            const successFields = [
                {
                    label: 'Fluxo',
                    value: isF110DefaultWorkflow ? 'Execução F110' : 'Documento FI',
                },
                {
                    label: 'Ambiente',
                    value: environment,
                },
                {
                    label: 'Tipo',
                    value: branchLabel,
                },
                {
                    label: 'Estado',
                    value: String(data.status || 'SUCESSO'),
                },
                documentNumber ? {
                    label: 'Documento',
                    value: documentNumber,
                } : null,
                isF110DefaultWorkflow ? {
                    label: 'Uso',
                    value: 'Guardado para a próxima Execução F110.',
                } : null,
            ].filter(Boolean).map((field) => `
                <div class="asi-fi-success-field">
                    <div class="asi-fi-success-label${field.label === 'Estado' ? ' asi-fi-success-label--status' : ''}">${escapeHtml(String(field.label))}</div>
                    <div class="asi-fi-success-value${field.label === 'Estado' ? ' asi-fi-success-value--status' : ''}">${escapeHtml(String(field.value))}</div>
                </div>
            `).join('');

            const successHtml = `
                <div class="asi-fi-success-title">${escapeHtml(isF110DefaultWorkflow ? 'Documento FI de apoio à Execução F110' : 'Documento FI padrão')} executado via RFC</div>
                <div class="asi-fi-success-grid">
                    ${successFields}
                </div>`;

            asiUpdateMessage(processingMessage.id, {
                text: isF110DefaultWorkflow
                    ? `Documento FI de apoio à Execução F110 guardado em ${environment} (${branchLabel}).${documentNumber ? ` Documento ${documentNumber}.` : ''}`
                    : `Documento FI padrão concluído em ${environment} (${branchLabel}).${documentNumber ? ` Documento ${documentNumber}.` : ''}`,
                html: successHtml,
                belowBubbleHtml: '',
                isProcessing: false,
                wide: true,
                bubbleClassName: 'asi-fi-success-bubble',
            });
            asiUpdateComposerState();
            asiReturnToQuickActionMenu(returnActionId);
            return;
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Não foi possível executar o documento FI em ${environment}.`,
                html: `${escapeHtml(`Não foi possível executar o documento FI em ${environment}.`)}<br><span style="color: var(--danger);">${escapeHtml(error.message || 'Falha desconhecida.').replace(/\n/g, '<br>')}</span>`,
                belowBubbleHtml: '',
                isProcessing: false,
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            asiReturnToQuickActionMenu(returnActionId);
        }
    }

    async function asiStartF110ProposalWorkflow(action, fiPayload, documentNumber, returnActionId = 'testes-unitarios') {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const config = asiGetF110ProposalConfig(action, fiPayload, documentNumber);
        const { environment, branch, branchLabel, operationType, payload } = config;
        const normalizedDocumentNumber = String(documentNumber || '').trim();

        if (!normalizedDocumentNumber) {
            asiAppendMessage(asiCreateMessage(
                'assistant',
                `Não foi possível iniciar a proposta F110 em ${environment}.`,
                {
                    html: `
                        <div style="font-weight:700;color:var(--danger);">Não foi possível iniciar a proposta F110 em ${environment}.</div>
                        <div style="margin-top:6px;color:var(--text-secondary);">O documento FI não devolveu um número válido.</div>
                    `
                }
            ));
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            asiReturnToQuickActionMenu(returnActionId);
            return;
        }

        if (branch === 'razao' || !operationType) {
            asiAppendMessage(asiCreateMessage(
                'assistant',
                `A proposta F110 automática não está disponível para ${branchLabel}.`,
                {
                    html: `
                        <div style="font-weight:700;color:var(--danger);">A proposta F110 automática não está disponível para ${branchLabel}.</div>
                        <div style="margin-top:6px;color:var(--text-secondary);">Este fluxo requer uma especificação funcional adicional para conta de Razão.</div>
                    `
                }
            ));
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            asiReturnToQuickActionMenu(returnActionId);
            return;
        }

        const missingFields = [];
        if (!payload.company_code) missingFields.push('empresa');
        if (!payload.payment_method) missingFields.push('forma de pagamento/cobrança');
        if (!payload.account_number) missingFields.push('conta');
        if (!payload.posting_date) missingFields.push('data de lançamento');

        if (missingFields.length > 0) {
            asiLogF110ProposalIssue(environment, branchLabel, missingFields, payload);
            asiAppendMessage(asiCreateMessage(
                'assistant',
                `Não foi possível iniciar a proposta F110 em ${environment}.`,
                {
                    html: `
                        <div style="font-weight:700;color:var(--danger);">Não foi possível iniciar a proposta F110 em ${environment}.</div>
                        <div style="margin-top:6px;color:var(--text-secondary);">Configuração em falta: ${escapeHtml(missingFields.join(', '))}.</div>
                    `
                }
            ));
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            asiReturnToQuickActionMenu(returnActionId);
            return;
        }

        const processingMessage = asiCreateMessage('assistant', `A criar a proposta F110 em ${environment} para o documento ${documentNumber}...`, {
            belowBubbleHtml: asiBuildThinkingIndicatorHtml(),
            isProcessing: true,
        });
        asiAppendMessage(processingMessage);

        try {
            const response = await fetch('/api/f110/proposal', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    environment,
                    operation_type: operationType,
                    company_code: payload.company_code,
                    payment_method: payload.payment_method,
                    account_number: payload.account_number,
                    posting_date: payload.posting_date,
                    next_due_date: payload.next_due_date || '',
                    document_number: normalizedDocumentNumber,
                }),
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok || data.ok === false || data.status === 'ERRO') {
                throw new Error(asiNormalizeErrorText(data.message || data.detail || `Falha HTTP ${response.status}`));
            }

            asiConversationState = {
                ...asiConversationState,
                lastF110ProposalPayload: payload,
                lastF110ProposalResult: data,
                lastFiDocumentNumber: normalizedDocumentNumber,
                lastFiDocumentEnvironment: environment,
                lastFiDocumentBranch: branch,
                lastFiDocumentWorkflow: 'f110_default_document',
            };
            asiUpdateMessage(processingMessage.id, {
                text: asiFormatF110ShortLabel(data),
                html: asiBuildF110ProposalCompactHtml(data, normalizedDocumentNumber),
                belowBubbleHtml: '',
                isProcessing: false,
                wide: true,
                bubbleClassName: 'asi-f110-proposal-bubble',
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            asiReturnToQuickActionMenu(returnActionId);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Erro ao executar a proposta F110 para ${normalizedDocumentNumber}.`,
                html: `
                    <div class="asi-f110-proposal-summary">
                        <div class="asi-f110-proposal-title" style="color:var(--danger);">Erro ao executar a proposta F110</div>
                        <div class="asi-f110-proposal-message">${escapeHtml(asiNormalizeErrorText(error, 'Falha desconhecida.')).replace(/\n/g, '<br>')}</div>
                    </div>
                `,
                belowBubbleHtml: '',
                isProcessing: false,
                wide: true,
                bubbleClassName: 'asi-f110-proposal-bubble',
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            asiReturnToQuickActionMenu(returnActionId);
        }
    }

    async function asiStartF110PaymentWorkflowFromLastProposal(returnActionId = 'testes-unitarios') {
        if (!(await asiEnsureWorkerOnlineOrWarn())) return;
        const proposalPayload = asiConversationState.lastF110ProposalPayload || null;
        const proposalResult = asiConversationState.lastF110ProposalResult || null;
        const documentNumber = String(
            asiConversationState.lastFiDocumentNumber
            || proposalResult?.document_number
            || proposalPayload?.document_number
            || ''
        ).trim();
        const environment = String(
            asiConversationState.lastFiDocumentEnvironment
            || proposalPayload?.environment
            || 'QAD'
        ).trim().toUpperCase();
        const branch = String(asiConversationState.lastFiDocumentBranch || 'fornecedor').trim().toLowerCase();

        if (!proposalPayload || !documentNumber) {
            asiAppendMessage(asiCreateMessage(
                'assistant',
                `N�o foi poss�vel iniciar o pagamento F110 em ${environment}.`,
                {
                    html: `
                        <div style="font-weight:700;color:var(--danger);">N�o foi poss�vel iniciar o pagamento F110 em ${environment}.</div>
                        <div style="margin-top:6px;color:var(--text-secondary);">É necess�rio executar primeiro a proposta e manter o mesmo contexto.</div>
                    `
                }
            ));
            return;
        }

        const paymentPayload = {
            environment,
            operation_type: 'pagamento',
            company_code: String(proposalPayload.company_code || '').trim().toUpperCase(),
            payment_method: String(proposalPayload.payment_method || '').trim().toUpperCase(),
            account_number: String(proposalPayload.account_number || '').trim().toUpperCase(),
            posting_date: String(proposalPayload.posting_date || '').trim(),
            next_due_date: String(proposalPayload.next_due_date || '').trim(),
            document_number: documentNumber,
            source_payload: proposalPayload,
        };

        if (!paymentPayload.company_code || !paymentPayload.payment_method || !paymentPayload.account_number || !paymentPayload.posting_date) {
            asiAppendMessage(asiCreateMessage(
                'assistant',
                `N�o foi poss�vel iniciar o pagamento F110 em ${environment}.`,
                {
                    html: `
                        <div style="font-weight:700;color:var(--danger);">N�o foi poss�vel iniciar o pagamento F110 em ${environment}.</div>
                        <div style="margin-top:6px;color:var(--text-secondary);">O contexto da proposta n�o contém empresa, conta, forma de pagamento ou data de lan�amento.</div>
                    `
                }
            ));
            return;
        }

        const processingMessage = asiCreateMessage('assistant', `A executar o ciclo F110 em ${environment} com os dados da proposta ${documentNumber}...`, {
            belowBubbleHtml: asiBuildThinkingIndicatorHtml(),
            isProcessing: true,
        });
        asiAppendMessage(processingMessage);

        try {
            const response = await fetch('/api/f110/payment', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(paymentPayload),
            });
            const data = await response.json().catch(() => ({}));
            if (!response.ok || data.ok === false || data.status === 'ERRO') {
                throw new Error(asiNormalizeErrorText(data.message || data.detail || `Falha HTTP ${response.status}`));
            }

            asiConversationState = {
                ...asiConversationState,
                lastF110ProposalResult: data,
                lastFiDocumentNumber: documentNumber,
                lastFiDocumentEnvironment: environment,
                lastFiDocumentBranch: branch,
                lastFiDocumentWorkflow: 'f110_default_document',
            };
            asiUpdateMessage(processingMessage.id, {
                text: `Ciclo F110 executado para ${documentNumber}.`,
                html: asiBuildF110ProposalCompactHtml(data, documentNumber),
                belowBubbleHtml: '',
                isProcessing: false,
                wide: true,
                bubbleClassName: 'asi-f110-proposal-bubble',
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
            asiReturnToQuickActionMenu(returnActionId);
        } catch (error) {
            asiUpdateMessage(processingMessage.id, {
                text: `Erro ao executar o ciclo F110 para ${documentNumber}.`,
                html: `
                    <div class="asi-f110-proposal-summary">
                        <div class="asi-f110-proposal-title" style="color:var(--danger);">Erro ao executar o ciclo F110</div>
                        <div class="asi-f110-proposal-message">${escapeHtml(asiNormalizeErrorText(error, 'Falha desconhecida.')).replace(/\n/g, '<br>')}</div>
                    </div>
                `,
                belowBubbleHtml: '',
                isProcessing: false,
                wide: true,
                bubbleClassName: 'asi-f110-proposal-bubble',
            });
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
        }
    }

    async function asiRunGlAccountByModel(action) {
        const environment = String(action.environment || 'DEV').toUpperCase();
        const account = window.prompt('Conta Razão a criar/estender (ex.: 61110210):', '');
        if (account === null) return;
        const targetCompany = window.prompt('Empresa de destino (ex.: 2110):', '');
        if (targetCompany === null) return;
        const modelCompany = window.prompt('Empresa-modelo (ex.: 2100):', '2100');
        if (modelCompany === null) return;
        const alternativeAccount = window.prompt('Conta alternativa (obrigatória fora de PT; deixe vazio para PT):', '');
        if (alternativeAccount === null) return;
        const summary = `Ambiente ${environment}\nConta ${account}\nEmpresa-modelo ${modelCompany}\nEmpresa de destino ${targetCompany}\nConta alternativa ${alternativeAccount || '(não aplicável)'}`;
        if (!window.confirm(`Confirma a criação por modelo?\n\n${summary}`)) return;

        const message = asiCreateMessage('assistant', `A criar a Conta Razão ${account} na empresa ${targetCompany} em ${environment}...`, { isProcessing: true });
        asiAppendMessage(message);
        asiConversationState = { ...asiConversationState, isBusy: true };
        asiUpdateComposerState();
        try {
            const response = await fetch('/api/jobs', {
                method: 'POST', headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ task: 'gl_account_create_by_model', params: {
                    environment, account, target_company: targetCompany,
                    model_company: modelCompany, alternative_account: alternativeAccount,
                    test_only: false
                }})
            });
            const created = await response.json();
            if (!response.ok || !created.id) throw new Error(created.detail || 'Não foi possível criar o job.');
            let job = null;
            for (let attempt = 0; attempt < 180; attempt += 1) {
                await new Promise(resolve => setTimeout(resolve, 1000));
                const poll = await fetch(`/api/jobs/${encodeURIComponent(created.id)}`);
                job = await poll.json();
                if (job.state === 'succeeded' || job.state === 'failed') break;
            }
            if (!job || job.state !== 'succeeded') throw new Error((job && (job.status || job.log)) || 'Timeout ao aguardar o worker.');
            const result = JSON.parse(job.status || '{}');
            if (!result.ok) throw new Error((result.messages || []).map(item => item.MESSAGE).filter(Boolean).join('\n') || result.status || 'Falha na criação.');
            asiUpdateMessage(message.id, {
                text: `Conta ${result.account} criada na empresa ${result.target_company}.`,
                html: `<strong>Conta Razão criada com sucesso.</strong><br>Ambiente: ${escapeHtml(result.environment)}<br>Conta: ${escapeHtml(result.account)}<br>Empresa: ${escapeHtml(result.target_company)}<br>Modelo: ${escapeHtml(result.model_company)}<br>Conta de grupo: ${escapeHtml(result.group_account || '-')}<br>Conta alternativa: ${escapeHtml(result.alternative_account || '-')}`,
                isProcessing: false
            });
        } catch (error) {
            asiUpdateMessage(message.id, { text: 'Falha ao criar Conta Razão.', html: asiBuildPfcgErrorHtml('Falha ao criar Conta Razão.', error.message || ''), isProcessing: false });
        } finally {
            asiConversationState = { ...asiConversationState, isBusy: false };
            asiUpdateComposerState();
        }
    }

    async function asiHandleQuickActionSelection(actionId, level, parentActionId = '', selectionGroupKey = '__root__') {
        if (ASI_PFCG_DYNAMIC_ACTION_IDS.has(actionId)) {
            asiHandlePfcgRoleDynamicAction(actionId);
            return;
        }

        if (actionId === ASI_MAIN_MENU_ACTION.id) {
            asiPresentMainMenu();
            return;
        }

        if (typeof actionId === 'string' && actionId.endsWith('-by-model') && actionId.indexOf('gl-account-') === 0) {
            const action = asiFindQuickAction(actionId, salsaAgentActions);
            await asiRunGlAccountByModel(action || {});
            return;
        }

        if (typeof actionId === 'string' && (actionId.endsWith('-excel') || actionId.endsWith('-new')) && actionId.indexOf('gl-account-') === 0) {
            asiAppendMessage(asiCreateMessage('assistant', 'Esta opção está preparada no menu, mas será implementada numa fase posterior. Utilize Individual → Por modelo.'));
            return;
        }

        if (typeof actionId === 'string' && actionId.indexOf('obyc-') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }

            if (actionId === 'obyc-analisar-excel') {
                asiConfigContext = 'obyc-analisar-excel';
                asiObycAnalysisMode = 'excel';
                asiAppendMessage(asiCreateMessage('user', 'Ficheiro Excel'));
                await asiStartObycExcelPreview();
                return;
            }

            if (actionId === 'obyc-analisar-individual') {
                asiConfigContext = 'obyc-analisar-individual';
                asiObycAnalysisMode = 'individual';
                asiAppendMessage(asiCreateMessage('user', 'Individual'));
                asiPresentObycTableSelection();
                asiUpdateComposerState();
                return;
            }

            if (actionId === 'obyc-excel-verificar') {
                asiAppendMessage(asiCreateMessage('user', 'Verificar'));
                await asiStartObycExcelValidation();
                asiUpdateComposerState();
                return;
            }

            if (actionId === 'obyc-excel-configurar') {
                asiAppendMessage(asiCreateMessage('user', 'Configurar'));
                asiAppendMessage(asiCreateMessage('assistant', 'O que deseja fazer na OBYC?', {
                    breadcrumb: asiBuildQuickActionBreadcrumb('obyc-analisar-excel', [asiPfcgSystem, 'Ficheiro Excel', 'Validar', 'Configurar']),
                    actions: [
                        { id: 'obyc-excel-configurar-criar', label: 'Criar Entradas', icon: 'settings', level: 0, parentActionId: 'obyc-analisar-excel', selectionGroupKey: 'obyc-excel-configurar' },
                        { id: 'obyc-excel-configurar-alterar', label: 'Alterar Entradas', icon: 'settings', level: 0, parentActionId: 'obyc-analisar-excel', selectionGroupKey: 'obyc-excel-configurar' },
                    ],
                    selectionGroupKey: 'obyc-excel-configurar',
                }));
                asiUpdateComposerState();
                return;
            }

            if (actionId === 'obyc-excel-configurar-criar' || actionId === 'obyc-excel-configurar-alterar') {
                const entryMode = actionId === 'obyc-excel-configurar-criar' ? 'criar' : 'alterar';
                asiAppendMessage(asiCreateMessage('user', entryMode === 'criar' ? 'Criar Entradas' : 'Alterar Entradas'));
                asiConfigContext = 'perfil';
                asiObycMode = 'configurar';
                asiObycConfigureEntryMode = entryMode;
                await asiStartObycOpenTransaction('configurar', entryMode);
                return;
            }

            if (actionId === 'obyc-excel-voltar') {
                asiAppendMessage(asiCreateMessage('user', 'Voltar ao menu'));
                asiConfigContext = 'perfil';
                asiObycAnalysisMode = '';
                asiConversationState = {
                    ...asiConversationState,
                    obycExcelPreviewJobId: '',
                    obycExcelValidationJobId: '',
                    obycExcelFileName: '',
                    obycExcelSheetName: '',
                    obycExcelHeaders: [],
                    obycExcelRows: [],
                    obycExcelRowCount: 0,
                    isBusy: false
                };
                asiPresentConfiguracoesMenu();
                asiUpdateComposerState();
                return;
            }

            if (actionId === 'obyc-table-t030' || actionId === 'obyc-table-t030k' || actionId === 'obyc-table-t030r' || actionId === 'obyc-table-other') {
                if (actionId === 'obyc-table-other') {
                    asiAppendMessage(asiCreateMessage('user', 'Outra tabela'));
                    asiAppendMessage(asiCreateMessage('assistant', 'Indique a tabela OBYC a consultar (ex.: T030K):'));
                    asiConversationState = { ...asiConversationState, awaitingInput: ASI_OBYC_ANALYSIS_TABLE_INPUT, isBusy: false };
                    asiUpdateComposerState();
                    const { input } = asiGetElements();
                    if (input) input.focus();
                    return;
                }

                const table = actionId === 'obyc-table-t030k' ? 'T030K' : actionId === 'obyc-table-t030r' ? 'T030R' : 'T030';
                asiObycAnalysisTable = table;
                asiAppendMessage(asiCreateMessage('user', table));
                asiConfigContext = 'perfil';
                asiObycMode = 'configurar';
                asiPresentObycFiltersPrompt(table);
                return;
            }
        }

        if (typeof actionId === 'string' && actionId.indexOf('otpm-') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }

            if (actionId === 'otpm-cadeias-pesquisa') {
                asiStartOtpmWorkflow();
                return;
            }

            if (actionId === 'otpm-upload-excel') {
                asiTriggerOtpmFileUpload();
                return;
            }

            if (actionId === 'otpm-select-excel') {
                await asiStartOtpmWindowsFileSelect();
                return;
            }

            if (actionId === 'otpm-dry-run') {
                await asiStartOtpmDryRun();
                return;
            }

            if (actionId === 'otpm-confirm-create') {
                await asiStartOtpmExecute();
                return;
            }

            if (actionId === 'otpm-voltar') {
                asiAppendMessage(asiCreateMessage('user', 'Voltar ao menu'));
                asiPresentConfiguracoesMenu();
                asiUpdateComposerState();
                return;
            }
        }

        if (typeof actionId === 'string' && actionId.indexOf('pfcg-system-') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            try {
                const sys = actionId.replace('pfcg-system-', '').toUpperCase();
                asiPfcgSystem = ['DEV', 'QAD', 'PRD', 'CUA'].indexOf(sys) >= 0 ? sys : 'PRD';

                asiSelectedActions = { ...asiSelectedActions, [selectionGroupKey || '__pfcg_system__']: actionId };
                asiRenderMessages();

                asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                asiAppendMessage(asiCreateMessage('user', `Sistema: ${asiPfcgSystem}`));
                if (asiConfigContext === 'obyc-configurar') {
                    const obycMode = asiObycMode;
                    asiConfigContext = 'perfil';
                    asiObycMode = 'configurar';
                    await asiStartObycOpenTransaction(obycMode);
                } else if (asiConfigContext === 'obyc-analisar') {
                    asiConfigContext = 'obyc-analisar';
                    asiObycMode = 'analisar';
                    asiObycAnalysisMode = '';
                    setTimeout(() => {
                        try {
                            asiPresentObycAnalysisModeMenu();
                            asiUpdateComposerState();
                        } catch (error) {
                            asiAppendMessage(asiCreateMessage('assistant', 'Não foi possível abrir o menu de análise da OBYC.', {
                                breadcrumb: asiBuildQuickActionBreadcrumb('obyc-analisar', [asiPfcgSystem]),
                                html: asiBuildPfcgErrorHtml(
                                    'Não foi possível abrir o menu de análise da OBYC.',
                                    asiNormalizeErrorText(error, 'Erro inesperado ao apresentar as opções de análise.')
                                )
                            }));
                            asiUpdateComposerState();
                        }
                    }, 0);
                } else if (asiConfigContext === 'condicao-pagamento-pesquisar-intervalo') {
                    asiConfigContext = 'perfil';
                    await asiStartZtermIntervalResearch(asiPfcgSystem);
                    return;
                } else if (asiConfigContext === 'condicao-pagamento-criar-copia') {
                    asiConfigContext = 'perfil';
                    await asiPromptZtermCopyDetails(asiPfcgSystem);
                    return;
                } else if (asiConfigContext === 'utilizador') {
                    const uNode = asiFindQuickAction('utilizador', salsaAgentActions);
                    asiAppendMessage(asiCreateMessage('assistant', 'Como deseja importar os utilizadores?', {
                        breadcrumb: asiBuildQuickActionBreadcrumb('utilizador', [asiPfcgSystem]),
                        actions: (uNode && Array.isArray(uNode.children)) ? uNode.children : [],
                        actionLevel: 2,
                        parentActionId: 'utilizador',
                        selectionGroupKey: 'utilizador'
                    }));
                } else {
                    asiAppendMessage(asiCreateMessage('assistant', 'O que deseja fazer com o Perfil de Autorização?', {
                        breadcrumb: asiBuildQuickActionBreadcrumb('perfil-autorizacao', [asiPfcgSystem]),
                        ...asiPostResultMenu()
                    }));
                }
                asiUpdateComposerState();
                return;
            } catch (error) {
                asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                asiAppendMessage(asiCreateMessage('assistant', 'Não foi possível concluir a seleção do sistema.', {
                    breadcrumb: asiBuildQuickActionBreadcrumb('obyc-analisar', [asiPfcgSystem]),
                    html: asiBuildPfcgErrorHtml(
                        'Não foi possível concluir a seleção do sistema.',
                        asiNormalizeErrorText(error, 'Erro inesperado ao processar o clique no sistema.')
                    )
                }));
                asiUpdateComposerState();
                return;
            }
        }

        if (actionId === 'user-search-by-username' || actionId === 'user-search-by-name' || actionId === 'user-search-by-email') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            if (actionId === 'user-search-by-username') {
                asiAppendMessage(asiCreateMessage('user', 'Pesquisar por User SAP'));
                asiAppendMessage(asiCreateMessage('assistant', 'Qual é o utilizador SAP? (ex.: CLOPES)'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_USER_SEARCH_INPUT_DIRECT, isBusy: false };
            } else if (actionId === 'user-search-by-name') {
                asiAppendMessage(asiCreateMessage('user', 'Pesquisar por Nome do colaborador'));
                asiAppendMessage(asiCreateMessage('assistant', 'Escreva o nome do colaborador (ou parte) a pesquisar no SAP:'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_USER_SEARCH_INPUT_NAME, isBusy: false };
            } else if (actionId === 'user-search-by-email') {
                asiAppendMessage(asiCreateMessage('user', 'Pesquisar por Email'));
                asiAppendMessage(asiCreateMessage('assistant', 'Escreva o email do colaborador a pesquisar no SAP:'));
                asiConversationState = { ...asiConversationState, awaitingInput: ASI_USER_SEARCH_INPUT_EMAIL, isBusy: false };
            }
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (typeof actionId === 'string' && actionId.indexOf('config-su53-env:') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            const envSel = actionId.replace('config-su53-env:', '').trim().toUpperCase();
            asiConfigSu53Env = ['PRD', 'QAD', 'DEV'].includes(envSel) ? envSel : 'PRD';
            asiAppendMessage(asiCreateMessage('user', `Ambiente: ${asiConfigSu53Env}`));
            asiAppendMessage(asiCreateMessage('assistant', `Indique o utilizador SAP para diagnóstico SU53 em ${asiConfigSu53Env}`, {
                breadcrumb: ['Configurações', 'SU53', asiConfigSu53Env]
            }));
            asiConversationState = { ...asiConversationState, awaitingInput: ASI_CONFIG_SU53_USER_INPUT, isBusy: false };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (actionId === 'config-su53-nova') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', 'Nova consulta SU53 (Configurações).'));
            asiAppendMessage(asiCreateMessage('assistant', 'Em qual ambiente SAP pretende consultar a SU53?', {
                breadcrumb: ['Configurações', 'SU53'],
                actions: [
                    { id: 'config-su53-env:PRD', label: 'PRD', icon: 'shield' },
                    { id: 'config-su53-env:QAD', label: 'QAD', icon: 'shield' },
                    { id: 'config-su53-env:DEV', label: 'DEV', icon: 'shield' },
                    { id: 'config-su53-voltar', label: 'Voltar às Configurações', icon: 'settings' }
                ],
                selectionGroupKey: 'config-su53-env'
            }));
            asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: false };
            asiUpdateComposerState();
            return;
        }

        if (actionId === 'config-su53-voltar') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', 'Voltar às Configurações.'));
            asiPresentConfiguracoesMenu();
            asiUpdateComposerState();
            return;
        }

        if (typeof actionId === 'string' && actionId.indexOf('projeto-perfil-su53-env:') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            const envSel = actionId.replace('projeto-perfil-su53-env:', '').trim().toUpperCase();
            asiProjetoPerfilSu53Env = envSel === 'QAD' ? 'QAD' : 'PRD';
            asiProjetoPerfilDeptoForSu53 = false;
            asiAppendMessage(asiCreateMessage('user', `Ambiente: ${asiProjetoPerfilSu53Env}`));
            asiAppendMessage(asiCreateMessage('assistant', `Como deseja executar o diagnóstico SU53 em ${asiProjetoPerfilSu53Env}?`, {
                breadcrumb: ['Projeto', 'Projeto Perfil de Autorização', 'SU53', asiProjetoPerfilSu53Env],
                actions: [
                    { id: 'projeto-perfil-su53-utilizador', label: 'Por Utilizador', icon: 'user-plus' },
                    { id: 'projeto-perfil-su53-departamento', label: 'Por Departamento', icon: 'layers' },
                    {
                        id: 'projeto-perfil-autorizacao',
                        label: 'Voltar ao Projeto Perfil',
                        icon: 'authorization',
                        prompt: 'Quero voltar ao menu Projeto Perfil de Autorização.',
                        followupText: 'Escolha uma opção de Projeto Perfil de Autorização:',
                        followupActionsSource: 'children'
                    }
                ],
                selectionGroupKey: 'projeto-perfil-su53-mode'
            }));
            asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: false };
            asiUpdateComposerState();
            return;
        }

        if (actionId === 'projeto-perfil-su53-utilizador') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiProjetoPerfilDeptoForSu53 = false;
            asiAppendMessage(asiCreateMessage('user', 'Quero fazer o diagnóstico SU53 por utilizador.'));
            asiAppendMessage(asiCreateMessage('assistant', `Indique o utilizador para diagnóstico SU53 em ${asiProjetoPerfilSu53Env} (deixe em branco ou digite * para todos os erros SU53 registados hoje):`, {
                breadcrumb: ['Projeto', 'Projeto Perfil de Autorização', 'SU53', asiProjetoPerfilSu53Env, 'Por Utilizador']
            }));
            asiConversationState = { ...asiConversationState, awaitingInput: ASI_PROJETO_PERFIL_SU53_USER_INPUT, isBusy: false };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (actionId === 'projeto-perfil-su53-departamento') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiProjetoPerfilDeptoForSu53 = true;
            asiAppendMessage(asiCreateMessage('user', `Quero fazer o diagnóstico SU53 por departamento (${asiProjetoPerfilSu53Env}).`));
            await asiStartProjetoPerfilJob('departamento', `Departamentos para Diagnóstico SU53 (${asiProjetoPerfilSu53Env})`, { subacao: 'listar' });
            return;
        }

        if (typeof actionId === 'string' && actionId.indexOf('projeto-perfil-su53-user:') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            const u = actionId.replace('projeto-perfil-su53-user:', '').trim();
            asiAppendMessage(asiCreateMessage('user', `Diagnóstico SU53 individual (${asiProjetoPerfilSu53Env}): ${u}`));
            await asiStartProjetoPerfilJob('su53', `Diagnóstico SU53 (${asiProjetoPerfilSu53Env}): ${u}`, { username: u, environment: asiProjetoPerfilSu53Env });
            return;
        }

        if (typeof actionId === 'string' && actionId.indexOf('projeto-perfil-depto:') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            const dep = actionId.replace('projeto-perfil-depto:', '').trim();
            asiAppendMessage(asiCreateMessage('user', dep));
            if (asiProjetoPerfilDeptoForSu53) {
                asiProjetoPerfilDeptoForSu53 = false;
                await asiStartProjetoPerfilJob('su53', `Diagnóstico SU53 (${asiProjetoPerfilSu53Env}) — ${dep}`, { departamento: dep, environment: asiProjetoPerfilSu53Env });
            } else {
                await asiStartProjetoPerfilJob('departamento', `Análise de Departamento: ${dep}`, { departamento: dep, subacao: 'analisar' });
            }
            return;
        }

        if (typeof actionId === 'string' && actionId.indexOf('projeto-perfil-atribuir-su53:') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            const parts = actionId.replace('projeto-perfil-atribuir-su53:', '').split(':');
            const u = (parts[0] || '').trim();
            const modo = (parts[1] || 'ambos').trim().toLowerCase();
            const modoLabel = modo === 'transacoes' ? 'transações' : (modo === 'objetos' ? 'objetos' : 'transações e objetos');
            asiAppendMessage(asiCreateMessage('user', `Atribuir ${modoLabel} em falta para ${u} (${asiProjetoPerfilSu53Env})`));
            await asiStartProjetoPerfilJob('atribuir_su53', `Atribuição SU53 (${modoLabel} · ${asiProjetoPerfilSu53Env}): ${u}`, { username: u, environment: asiProjetoPerfilSu53Env, subacao: modo });
            return;
        }

        const action = asiFindQuickAction(actionId, salsaAgentActions);
        if (!action) return;

        if (actionId === 'obyc') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiConfigContext = 'obyc';
            asiAppendMessage(asiCreateMessage('user', action.prompt || 'Quero trabalhar com a OBYC.'));
            asiAppendMessage(asiCreateMessage('assistant', 'O que deseja fazer em OBYC?', {
                breadcrumb: asiBuildQuickActionBreadcrumb('obyc'),
                actions: [
                    {
                        id: 'obyc-configurar',
                        label: 'Configurar',
                        icon: 'settings',
                        level: 0,
                        parentActionId: 'obyc',
                        selectionGroupKey: 'obyc',
                    },
                    {
                        id: 'obyc-analisar',
                        label: 'Analisar',
                        icon: 'analysis',
                        level: 0,
                        parentActionId: 'obyc',
                        selectionGroupKey: 'obyc',
                    },
                    ASI_MAIN_MENU_ACTION,
                ],
                selectionGroupKey: 'obyc',
            }));
            asiUpdateComposerState();
            return true;
        }

        if (actionId === 'obyc-configurar' || actionId === 'obyc-analisar') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiConfigContext = actionId;
            asiObycMode = actionId === 'obyc-analisar' ? 'analisar' : 'configurar';
            asiAppendMessage(asiCreateMessage('user', action.prompt || actionId));
            asiAppendMessage(asiCreateMessage('assistant', asiObycMode === 'analisar'
                ? 'Em que sistema quer analisar a OBYC?'
                : 'Em que sistema quer configurar a OBYC?', {
                    breadcrumb: asiBuildQuickActionBreadcrumb(actionId),
                    actions: ASI_PFCG_SYSTEM_ACTIONS,
                    selectionGroupKey: 'obyc-system',
                }));
            asiUpdateComposerState();
            return true;
        }

        if (actionId === 'condicao-pagamento') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiConfigContext = 'condicao-pagamento';
            const node = asiFindQuickAction('condicao-pagamento', salsaAgentActions);
            asiAppendMessage(asiCreateMessage('user', action.prompt || 'Quero trabalhar com Condição de pagamento.'));
            asiAppendMessage(asiCreateMessage('assistant', 'O que deseja fazer em Condição de pagamento?', {
                breadcrumb: asiBuildQuickActionBreadcrumb('condicao-pagamento'),
                actions: (node && Array.isArray(node.children)) ? node.children : [],
                parentActionId: 'condicao-pagamento',
                selectionGroupKey: 'condicao-pagamento',
            }));
            asiUpdateComposerState();
            return true;
        }

        if (actionId === 'condicao-pagamento-pesquisar-intervalo') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiConfigContext = 'condicao-pagamento-pesquisar-intervalo';
            asiAppendMessage(asiCreateMessage('user', action.prompt || 'Quero pesquisar o próximo código de condição de pagamento disponível via RFC.'));
            asiAppendMessage(asiCreateMessage('assistant', 'Em que sistema quer pesquisar o intervalo?', {
                breadcrumb: asiBuildQuickActionBreadcrumb('condicao-pagamento-pesquisar-intervalo'),
                actions: ASI_PFCG_SYSTEM_ACTIONS,
                selectionGroupKey: 'condicao-pagamento-system-interval',
            }));
            asiUpdateComposerState();
            return true;
        }

        if (actionId === 'condicao-pagamento-criar-copia') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiConfigContext = 'condicao-pagamento-criar-copia';
            asiAppendMessage(asiCreateMessage('user', action.prompt || 'Quero criar uma nova condição de pagamento por cópia.'));
            asiAppendMessage(asiCreateMessage('assistant', 'Em que sistema quer criar a condição por cópia?', {
                breadcrumb: asiBuildQuickActionBreadcrumb('condicao-pagamento-criar-copia'),
                actions: ASI_PFCG_SYSTEM_ACTIONS,
                selectionGroupKey: 'condicao-pagamento-system-copy',
            }));
            asiUpdateComposerState();
            return true;
        }

        if (actionId === 'condicao-pagamento-criar-individual') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt || 'Quero criar uma condição de pagamento individualmente.'));
            asiAppendMessage(asiCreateMessage('assistant', 'ℹ️ A funcionalidade "Criar Individualmente" está em desenvolvimento. Utilize a opção "Criar por Cópia" para efetuar novas condições com base num modelo.', {
                breadcrumb: asiBuildQuickActionBreadcrumb('condicao-pagamento-criar-individual'),
                actions: [
                    { id: 'condicao-pagamento-criar-copia', label: 'Criar por Cópia', icon: 'copy' },
                    ASI_MAIN_MENU_ACTION
                ],
                selectionGroupKey: 'condicao-pagamento-individual-notice'
            }));
            asiUpdateComposerState();
            return true;
        }

        if (typeof actionId === 'string' && actionId.indexOf('zterm-copy-preset:') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            const presetCode = actionId.replace('zterm-copy-preset:', '').trim();
            await asiPromptZtermCopyDetails(asiPfcgSystem, presetCode);
            return true;
        }

        // Passo "Em que sistema?" antes dos menus de Perfil de Autorizacao / Utilizador.
        if (actionId === 'perfil-autorizacao' || actionId === 'utilizador') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiConfigContext = actionId;

            // Marca a opção clicada (ex.: "Utilizador") como selecionada e volta a
            // renderizar as mensagens anteriores para o botão ficar em cinza claro.
            const clickedPath = asiFindActionPath(actionId, salsaAgentActions) || [];
            const nextSelectedActions = { '__root__': null };
            if (clickedPath.length > 0) {
                nextSelectedActions['__root__'] = clickedPath[0].id;
                for (let i = 1; i < clickedPath.length; i += 1) {
                    nextSelectedActions[clickedPath[i - 1].id] = clickedPath[i].id;
                }
            } else {
                nextSelectedActions[selectionGroupKey || '__root__'] = actionId;
            }
            asiSelectedActions = nextSelectedActions;
            asiRenderMessages();

            const node = asiFindQuickAction(actionId, salsaAgentActions);
            asiAppendMessage(asiCreateMessage('user', node && node.prompt ? node.prompt : ''));
            asiAppendMessage(asiCreateMessage('assistant', 'Em que sistema quer trabalhar?', {
                breadcrumb: asiBuildQuickActionBreadcrumb(actionId),
                actions: actionId === 'utilizador' ? ASI_USER_SYSTEM_ACTIONS : ASI_PFCG_SYSTEM_ACTIONS,
                actionLevel: 2,
                parentActionId: actionId,
                selectionGroupKey: '__pfcg_system__'
            }));
            asiUpdateComposerState();
            return;
        }
        if (typeof actionId === 'string' && actionId.indexOf('cuarm|') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            const parts = actionId.split('|');
            const u = parts[1] || '';
            const role = parts.slice(2).join('|');
            asiAppendMessage(asiCreateMessage('user', `Remover ${role} de ${u}`));
            asiAppendMessage(asiCreateMessage('assistant', 'Qual é o subsistema (SUBSYSTEM na SU10, ex.: S4DCLNT100)?'));
            asiConversationState = { ...asiConversationState, awaitingInput: ASI_CUA_RM_SUB_INPUT, cuaRm: { username: u, agr_name: role } };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (typeof actionId === 'string' && actionId.indexOf('projeto-perfil-atribuir-su53:') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            const u = actionId.replace('projeto-perfil-atribuir-su53:', '').trim();
            asiAppendMessage(asiCreateMessage('user', `Atribuir objetos e funções em falta para ${u}`));
            await asiStartProjetoPerfilJob('atribuir_su53', `Atribuição SU53: ${u}`, { username: u, environment: 'PRD' });
            return;
        }

        if (typeof actionId === 'string' && actionId.indexOf('pfcg-system-') === 0) {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            try {
                const sys = actionId.replace('pfcg-system-', '').toUpperCase();
                asiPfcgSystem = ['DEV', 'QAD', 'PRD', 'CUA'].indexOf(sys) >= 0 ? sys : 'PRD';

                // Marca o sistema escolhido (ex.: "PRD") como selecionado e volta a
                // renderizar as mensagens anteriores para o botão ficar em cinza claro.
                asiSelectedActions = { ...asiSelectedActions, [selectionGroupKey || '__pfcg_system__']: actionId };
                asiRenderMessages();

                asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                asiAppendMessage(asiCreateMessage('user', `Sistema: ${asiPfcgSystem}`));
                if (asiConfigContext === 'obyc-configurar') {
                    const obycMode = asiObycMode;
                    asiConfigContext = 'perfil';
                    asiObycMode = 'configurar';
                    await asiStartObycOpenTransaction(obycMode);
                } else if (asiConfigContext === 'obyc-analisar') {
                    asiConfigContext = 'obyc-analisar';
                    asiObycMode = 'analisar';
                    asiObycAnalysisMode = '';
                    setTimeout(() => {
                        try {
                            asiPresentObycAnalysisModeMenu();
                            asiUpdateComposerState();
                        } catch (error) {
                            asiAppendMessage(asiCreateMessage('assistant', 'Não foi possível abrir o menu de análise da OBYC.', {
                                breadcrumb: asiBuildQuickActionBreadcrumb('obyc-analisar', [asiPfcgSystem]),
                                html: asiBuildPfcgErrorHtml(
                                    'Não foi possível abrir o menu de análise da OBYC.',
                                    asiNormalizeErrorText(error, 'Erro inesperado ao apresentar as opções de análise.')
                                )
                            }));
                            asiUpdateComposerState();
                        }
                    }, 0);
                } else if (asiConfigContext === 'utilizador') {
                    const uNode = asiFindQuickAction('utilizador', salsaAgentActions);
                    asiAppendMessage(asiCreateMessage('assistant', 'Como deseja importar os utilizadores?', {
                        breadcrumb: asiBuildQuickActionBreadcrumb('utilizador', [asiPfcgSystem]),
                        actions: (uNode && Array.isArray(uNode.children)) ? uNode.children : [],
                        actionLevel: 2,
                        parentActionId: 'utilizador',
                        selectionGroupKey: 'utilizador'
                    }));
                } else {
                    asiAppendMessage(asiCreateMessage('assistant', 'O que deseja fazer com o Perfil de Autorização?', {
                        breadcrumb: asiBuildQuickActionBreadcrumb('perfil-autorizacao', [asiPfcgSystem]),
                        ...asiPostResultMenu()
                    }));
                }
                asiUpdateComposerState();
                return;
            } catch (error) {
                asiConversationState = { ...asiConversationState, isBusy: false, awaitingInput: '' };
                asiAppendMessage(asiCreateMessage('assistant', 'Não foi possível concluir a seleção do sistema.', {
                    breadcrumb: asiBuildQuickActionBreadcrumb('obyc-analisar', [asiPfcgSystem]),
                    html: asiBuildPfcgErrorHtml(
                        'Não foi possível concluir a seleção do sistema.',
                        asiNormalizeErrorText(error, 'Erro inesperado ao processar o clique no sistema.')
                    )
                }));
                asiUpdateComposerState();
                return;
            }
        }

        const numericLevel = Number(level);

        const actionPath = asiFindActionPath(actionId, salsaAgentActions) || [];
        // Preserva o sistema já escolhido (ex.: "PRD") para a hierarquia percorrida
        // continuar a aparecer nas mensagens seguintes, mesmo em níveis mais fundos.
        const nextSelectedActions = { '__root__': null, '__pfcg_system__': asiSelectedActions['__pfcg_system__'] };

        if (actionPath.length > 0) {
            nextSelectedActions['__root__'] = actionPath[0].id;
            for (let i = 1; i < actionPath.length; i += 1) {
                nextSelectedActions[actionPath[i - 1].id] = actionPath[i].id;
            }
        }

        if (!actionPath.length) {
            nextSelectedActions[selectionGroupKey || '__root__'] = action.id;
        }

        asiSelectedActions = nextSelectedActions;

        const nextConversationState = asiDefaultConversationState();
        if (action.processo || action.subprocesso || action.mode || action.environment || action.branch || action.workflow) {
            Object.assign(nextConversationState, {
                processo: action.processo || '',
                subprocesso: action.subprocesso || '',
                actionId: action.id,
                mode: action.mode || '',
                selectedFiEnvironment: action.environment || '',
                selectedFiBranch: action.branch || '',
                selectedFiWorkflow: action.workflow || ''
            });
        }
        asiConversationState = nextConversationState;

        asiRenderMessages();

        if (String(action.workflow || '').trim().toLowerCase() === 'f110_default_document') {
            asiStartF110DefaultWorkflow(action);
            return;
        }

        if (asiIsFiDefaultQuickAction(action)) {
            asiStartFiDefaultJob(action);
            return;
        }

        if (action.id === 'pfcg-role-analyze-transacao') {
            if (asiChatMockTimer) {
                clearTimeout(asiChatMockTimer);
                asiChatMockTimer = null;
            }

            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiAppendMessage(asiCreateMessage('assistant', 'Qual é o código de transação? (ex.: FB01)'));
            asiConversationState = {
                ...asiConversationState,
                awaitingInput: ASI_PFCG_TCODE_INPUT
            };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (action.id === 'pfcg-role-analyze-objeto') {
            if (asiChatMockTimer) {
                clearTimeout(asiChatMockTimer);
                asiChatMockTimer = null;
            }

            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiAppendMessage(asiCreateMessage('assistant', 'Qual é o objeto de autorização? (ex.: S_TCODE)'));
            asiConversationState = {
                ...asiConversationState,
                awaitingInput: ASI_PFCG_AUTHOBJ_INPUT
            };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (action.id === 'user-search') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiAppendMessage(asiCreateMessage('assistant', 'Escreva o nome (ou parte) a pesquisar:'));
            asiConversationState = { ...asiConversationState, awaitingInput: ASI_USER_SEARCH_INPUT };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (action.id === 'pfcg-role-analyze-pesquisar' || action.id === 'pfcg-delete-search-text') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiAppendMessage(asiCreateMessage(
                'assistant',
                action.followupText || 'Escreva o padrão a pesquisar, usando * como curinga (ex.: Z*EQUIPA*):'
            ));
            asiConversationState = { ...asiConversationState, awaitingInput: ASI_PFCG_ROLE_SEARCH_INPUT };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (action.id === 'cua-remove') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiAppendMessage(asiCreateMessage('assistant', 'Qual é o utilizador SAP? (ex.: CLOPES)'));
            asiConversationState = { ...asiConversationState, awaitingInput: ASI_CUA_RM_USER_INPUT };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (action.id === 'user-individual-password') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiPresentUserSearchOptions('user-individual-password', 'Para alterar a senha, como deseja identificar o utilizador?');
            return;
        }

        if (action.id === 'user-individual-unlock') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiPresentUserSearchOptions('user-individual-unlock', 'Para desbloquear o utilizador, como deseja identificá-lo?');
            return;
        }

        if (action.id === 'cua-adicionar') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiAppendMessage(asiCreateMessage('assistant', `Adicionar função a utilizador em ${asiPfcgSystem}. Como deseja prosseguir?`, {
                actions: [
                    { id: 'cua-add-excel', label: 'Selecionar Excel', icon: 'upload' },
                    { id: 'cua-add-individual', label: 'Individualmente', icon: 'user-plus' }
                ],
                actionLevel: 3,
                parentActionId: 'cua-adicionar',
                selectionGroupKey: '__cua_add__'
            }));
            asiUpdateComposerState();
            return;
        }
        if (action.id === 'cua-add-excel') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', 'Importar em Massa'));
            asiStartCuaAdicionarExcel();
            return;
        }
        if (action.id === 'cua-add-individual') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', 'Individual'));
            asiAppendMessage(asiCreateMessage('assistant', action.followupText, {
                actions: action.children,
                actionLevel: 3,
                parentActionId: action.id,
                selectionGroupKey: action.id
            }));
            asiConversationState = { ...asiConversationState, awaitingInput: '', cuaAdd: {} };
            asiUpdateComposerState();
            return;
        }

        if (action.id === 'user-individual-create') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiStartUserCreate();
            return;
        }

        if (action.id === 'pfcg-role-analyze-utilizador'
            || action.id === 'user-analyze-roles'
            || action.id === 'user-analyze-master'
            || action.id === 'user-analyze-personal') {
            if (asiChatMockTimer) {
                clearTimeout(asiChatMockTimer);
                asiChatMockTimer = null;
            }
            const kind = action.id === 'user-analyze-master' ? 'master'
                : action.id === 'user-analyze-personal' ? 'personal'
                : 'roles';

            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiAppendMessage(asiCreateMessage('assistant', 'Qual é o utilizador SAP? (ex.: CLOPES)'));
            asiConversationState = {
                ...asiConversationState,
                awaitingInput: ASI_PFCG_USER_INPUT,
                pfcgUserKind: kind
            };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (action.id === 'pfcg-composta-analyze'
            || action.id === 'pfcg-role-analyze-funcao-individual'
            || action.id === 'pfcg-delete-search-name') {
            if (asiChatMockTimer) {
                clearTimeout(asiChatMockTimer);
                asiChatMockTimer = null;
            }

            asiAppendMessage(asiCreateMessage('user', action.prompt));
            const assistantPrompt = action.followupText || (action.id === 'pfcg-composta-analyze'
                ? `Qual é o nome da Função Composta que deseja analisar em ${asiPfcgSystem}?`
                : `Qual é o nome do Perfil de Autorização que deseja analisar em ${asiPfcgSystem}?`);
            asiAppendMessage(asiCreateMessage('assistant', assistantPrompt));
            asiConversationState = {
                ...asiConversationState,
                awaitingInput: ASI_PFCG_AWAITING_INPUT
            };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (action.id === 'pfcg-create-select-excel'
            || action.id === 'pfcg-composta-select-excel'
            || action.id === 'pfcg-role-analyze-funcao-excel') {
            if (asiChatMockTimer) {
                clearTimeout(asiChatMockTimer);
                asiChatMockTimer = null;
            }

            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiStartPfcgCreateExcelSelection();
            return;
        }

        if (action.id === 'pfcg-create-individual') {
            if (asiChatMockTimer) {
                clearTimeout(asiChatMockTimer);
                asiChatMockTimer = null;
            }

            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiStartPfcgIndividualCreate();
            return;
        }

        if (action.id === 'pfcg-composta-individual') {
            if (asiChatMockTimer) {
                clearTimeout(asiChatMockTimer);
                asiChatMockTimer = null;
            }

            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiStartPfcgCompostaIndividualCreate();
            return;
        }

        if (action.id === 'pfcg-delete-individual') {
            if (asiChatMockTimer) {
                clearTimeout(asiChatMockTimer);
                asiChatMockTimer = null;
            }

            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiStartPfcgIndividualDelete();
            return;
        }

        if (action.id === 'projeto-perfil-execucao') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiStartProjetoPerfilJob('execucao', 'Execução Completa do Projeto Perfil', { assumir_sim: true });
            return;
        }

        if (action.id === 'projeto-perfil-departamento') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiProjetoPerfilDeptoForSu53 = false;
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiStartProjetoPerfilJob('departamento', 'Departamentos do Projeto Perfil', { subacao: 'listar' });
            return;
        }

        if (action.id === 'projeto-perfil-utilizador') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiAppendMessage(asiCreateMessage('assistant', 'Por favor, indique o ID SAP do utilizador a auditar (ex.: JDOE):'));
            asiConversationState = { ...asiConversationState, awaitingInput: ASI_PROJETO_PERFIL_UTILIZADOR_INPUT, isBusy: false };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (action.id === 'projeto-perfil-pesquisa') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiAppendMessage(asiCreateMessage('assistant', 'Indique o código da transação a pesquisar no projeto (ex.: ME23N, FB01):'));
            asiConversationState = { ...asiConversationState, awaitingInput: ASI_PROJETO_PERFIL_PESQUISA_TCODE_INPUT, isBusy: false };
            asiUpdateComposerState();
            const { input } = asiGetElements();
            if (input) input.focus();
            return;
        }

        if (action.id === 'projeto-perfil-corrigir') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiStartProjetoPerfilJob('corrigir', 'Correção de Sincronização Posterior', { assumir_sim: true });
            return;
        }

        if (action.id === 'config-su53') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiAppendMessage(asiCreateMessage('assistant', 'Em qual ambiente SAP pretende consultar a SU53?', {
                breadcrumb: ['Configurações', 'SU53'],
                actions: [
                    { id: 'config-su53-env:PRD', label: 'PRD', icon: 'shield' },
                    { id: 'config-su53-env:QAD', label: 'QAD', icon: 'shield' },
                    { id: 'config-su53-env:DEV', label: 'DEV', icon: 'shield' },
                    { id: 'config-su53-voltar', label: 'Voltar às Configurações', icon: 'settings' }
                ],
                selectionGroupKey: 'config-su53-env'
            }));
            asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: false };
            asiUpdateComposerState();
            return;
        }

        if (action.id === 'projeto-perfil-su53') {
            if (asiChatMockTimer) { clearTimeout(asiChatMockTimer); asiChatMockTimer = null; }
            asiProjetoPerfilDeptoForSu53 = false;
            asiAppendMessage(asiCreateMessage('user', action.prompt));
            asiAppendMessage(asiCreateMessage('assistant', 'Em qual ambiente pretende verificar os erros SU53?', {
                breadcrumb: ['Projeto', 'Projeto Perfil de Autorização', 'SU53'],
                actions: [
                    { id: 'projeto-perfil-su53-env:PRD', label: 'PRD', icon: 'shield' },
                    { id: 'projeto-perfil-su53-env:QAD', label: 'QAD', icon: 'shield' },
                    {
                        id: 'projeto-perfil-autorizacao',
                        label: 'Voltar ao Projeto Perfil',
                        icon: 'authorization',
                        prompt: 'Quero voltar ao menu Projeto Perfil de Autorização.',
                        followupText: 'Escolha uma opção de Projeto Perfil de Autorização:',
                        followupActionsSource: 'children'
                    }
                ],
                selectionGroupKey: 'projeto-perfil-su53-env'
            }));
            asiConversationState = { ...asiConversationState, awaitingInput: '', isBusy: false };
            asiUpdateComposerState();
            return;
        }

        const sendOptions = {};
        if (action.followupText) {
            sendOptions.assistantText = action.followupText;
        }
        if (action.followupActionsSource === 'children' && Array.isArray(action.children) && action.children.length > 0) {
            sendOptions.assistantActions = action.children;
            sendOptions.assistantActionLevel = numericLevel + 1;
            sendOptions.assistantParentActionId = action.id;
            sendOptions.assistantSelectionGroupKey = action.id;
        }

        asiSendQuickMessage(action.prompt, sendOptions);
    }

    function asiBindChat() {
        const { input, send, messages } = asiGetElements();
        if (!input || !send || !messages) return;

        if (!input.dataset.bound) {
            input.addEventListener('input', asiUpdateComposerState);
            input.addEventListener('keydown', function(event) {
                if (event.key === 'Enter' && !event.shiftKey) {
                    event.preventDefault();
                    asiSendMessage();
                }
            });
            input.dataset.bound = 'true';
        }

        if (!send.dataset.bound) {
            send.addEventListener('click', asiSendMessage);
            send.dataset.bound = 'true';
        }

        if (!messages.dataset.bound) {
            messages.addEventListener('click', function(event) {
                const pickUserBtn = event.target.closest('.asi-btn-pick-user');
                if (pickUserBtn) {
                    const pickedUsername = pickUserBtn.getAttribute('data-username') || '';
                    if (pickedUsername) {
                        const targetAction = asiConversationState.userSearchTargetAction || 'user-individual-password';
                        asiAppendMessage(asiCreateMessage('user', `Selecionado: ${pickedUsername}`));
                        asiExecuteUserTargetAction(targetAction, pickedUsername);
                        return;
                    }
                }

                const quickAction = event.target.closest('[data-agent-action-id]');
                if (!quickAction) return;
                const actionId = quickAction.getAttribute('data-agent-action-id') || '';
                const level = quickAction.getAttribute('data-agent-action-level') || '0';
                const parentActionId = quickAction.getAttribute('data-agent-parent-action-id') || '';
                const selectionGroupKey = quickAction.getAttribute('data-agent-selection-group-key') || '__root__';
                asiHandleQuickActionSelection(actionId, level, parentActionId, selectionGroupKey);
            });
            messages.dataset.bound = 'true';
        }
    }

    function asiInitChat() {
        const { input } = asiGetElements();
        asiBindChat();

        if (!asiChatInitialized) {
            asiStopPfcgPolling();
            asiConversationState = asiDefaultConversationState();
            asiChatHistory = [
                asiCreateMessage('assistant', asiDefaultGreeting(), {
                    actions: salsaAgentActions,
                    actionLevel: 0,
                    selectionGroupKey: '__root__'
                })
            ];
            asiChatInitialized = true;
        }

        asiRenderMessages();
        asiUpdateComposerState();

        if (input) {
            input.focus();
        }
    }

    function renderKpiModalTable(filtered, tbody) {
        tbody.innerHTML = '';

        if (filtered.length === 0) {
            tbody.innerHTML = `
                <tr>
                    <td colspan="6" style="padding: 32px 16px; text-align: center; color: var(--text-secondary);">
                        Nenhum job encontrado para esta categoria.
                    </td>
                </tr>
            `;
        } else {
            filtered.forEach(job => {
                const tr = document.createElement('tr');
                tr.className = 'kpi-table-row';
                
                const shortId = job.id.substring(0, 8);
                const dateStr = new Date(job.created_at).toLocaleString('pt-PT', { 
                    day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit'
                });
                
                const proc = job.params ? (job.params.subprocesso || job.params.processo || job.task) : job.task;
                const env = job.ambiente || job.params?.ambiente || 'DEV';
                
                let badgeClass = '';
                let badgeText = job.state;
                if (job.state === 'running') { badgeClass = 'running'; badgeText = 'executando'; }
                else if (job.state === 'pending') { badgeClass = 'pending'; badgeText = 'pendente'; }
                else if (job.state === 'succeeded') { badgeClass = 'success'; badgeText = 'sucesso'; }
                else if (job.state === 'failed') { badgeClass = 'failed'; badgeText = 'erro'; }
                
                let archivedBadge = '';
                if (job.is_archived) {
                    archivedBadge = ` <span style="font-size: 10px; opacity: 0.7; color: var(--text-secondary); font-style: italic;">(arquivado)</span>`;
                }

                tr.innerHTML = `
                    <td style="padding: 12px 16px; font-family: monospace; font-weight: bold; color: var(--text-secondary);">#${shortId}</td>
                    <td style="padding: 12px 16px; white-space: nowrap;">${dateStr}</td>
                    <td style="padding: 12px 16px; font-weight: 600; color: var(--text-primary); max-width: 250px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;" title="${escapeHtml(proc)}">${escapeHtml(proc)}</td>
                    <td style="padding: 12px 16px;">
                        <span style="font-size: 11px; font-weight: bold; padding: 2px 6px; background: rgba(0,0,0,0.03); border: 1px solid var(--border-color); border-radius: 4px;">${escapeHtml(env)}</span>
                    </td>
                    <td style="padding: 12px 16px;">
                        <span class="badge ${badgeClass}">${badgeText}</span>${archivedBadge}
                    </td>
                    <td style="padding: 12px 16px; text-align: center;">
                        <button class="btn btn-primary" style="padding: 4px 10px; font-size: 11px; border-radius: 6px;" onclick="selectAndFocusJob('${job.id}')">🔍 Focar</button>
                    </td>
                `;
                tbody.appendChild(tr);
            });
        }
    }

    function openKpiJobsModal(type) {
        const modalKpi = document.getElementById('modal-kpi-jobs');
        const titleEl = document.getElementById('kpi-jobs-modal-title');
        const subtitleEl = document.getElementById('kpi-jobs-modal-subtitle');
        const tbody = document.getElementById('kpi-jobs-modal-table-body');
        
        let filtered = [];
        let title = '';
        let subtitle = '';
        const now = new Date();

        if (type === 'running') {
            filtered = allJobs.filter(j => j.state === 'running');
            title = '⚡ Jobs em Execução';
            subtitle = 'Lista de todos os scripts que estão a ser executados no SAP neste momento.';
            renderKpiModalTable(filtered, tbody);
        } else if (type === 'pending') {
            filtered = allJobs.filter(j => j.state === 'pending');
            title = '⏳ Jobs Pendentes na Fila';
            subtitle = 'Lista de pedidos agendados a aguardar a libertação de um worker Windows.';
            renderKpiModalTable(filtered, tbody);
        } else if (type === 'success') {
            filtered = allJobs.filter(j => j.state === 'succeeded' && new Date(j.created_at).toDateString() === now.toDateString());
            title = '🟢 Jobs Concluídos Hoje';
            subtitle = 'Lista de rotinas terminadas com sucesso total no dia de hoje.';
            renderKpiModalTable(filtered, tbody);
        } else if (type === 'failed') {
            filtered = allJobs.filter(j => j.state === 'failed' && new Date(j.created_at).toDateString() === now.toDateString());
            title = '🔴 Jobs com Erro Hoje';
            subtitle = 'Lista de pedidos que falharam ou foram cancelados hoje. Requerem verificação do log.';
            renderKpiModalTable(filtered, tbody);
        } else if (type === 'archived') {
            title = '📦 Histórico de Jobs Arquivados';
            subtitle = 'Lista de jobs arquivados que foram ocultados do painel principal.';
            tbody.innerHTML = `
                <tr>
                    <td colspan="6" style="padding: 32px 16px; text-align: center; color: var(--text-secondary);">
                        <span style="display:inline-block; animation: spin 0.7s linear infinite; margin-right: 6px;">↻</span> A carregar histórico arquivado...
                    </td>
                </tr>
            `;
            fetch('/api/jobs?include_archived=true&limit=100')
                .then(res => res.json())
                .then(data => {
                    const archived = (data.jobs || []).filter(j => j.is_archived);
                    renderKpiModalTable(archived, tbody);
                })
                .catch(err => {
                    tbody.innerHTML = `
                        <tr>
                            <td colspan="6" style="padding: 32px 16px; text-align: center; color: var(--danger);">
                                Erro ao carregar histórico: ${err.message}
                            </td>
                        </tr>
                    `;
                });
        }

        titleEl.textContent = title;
        subtitleEl.textContent = subtitle;
        modalKpi.classList.add('active');
    }

    async function selectAndFocusJob(jobId) {
        let job = allJobs.find(j => j.id === jobId);
        if (!job) {
            try {
                const res = await fetch(`/api/jobs/${encodeURIComponent(jobId)}`);
                if (res.ok) {
                    const data = await res.json();
                    if (data) {
                        allJobs.push(data);
                    }
                }
            } catch (err) {
                console.error("Erro ao carregar detalhes do job arquivado:", err);
            }
        }
        activeJobId = jobId;
        document.getElementById('modal-kpi-jobs').classList.remove('active');
        renderQueue();
    }

    let pollInterval = null;
    let lastPollWasActive = null;

    function startPolling() {
        // Adaptive polling: 2.5s when jobs are running/pending, 8s when idle
        const hasActiveJobs = allJobs.some(j => j.state === 'running' || j.state === 'pending');
        const targetInterval = hasActiveJobs ? 2500 : 8000;

        if (lastPollWasActive !== hasActiveJobs) {
            lastPollWasActive = hasActiveJobs;
            if (pollInterval) clearInterval(pollInterval);
            pollInterval = setInterval(async () => {
                await loadJobs();
                startPolling(); // re-evaluate interval after each load
            }, targetInterval);
        }
    }

    // --- JIRA View and Synchronization Logic ---
    let jiraTickets = [];
    let jiraClosedTickets = [];
    let jiraSortColumn = null;
    let jiraSortAscending = true;
    // Equipa por defeito (Core Systems) aplicada uma vez por carregamento da página.
    let jiraTeamDefaultApplied = false;
    let activeKpiCardFilter = null;

    const TEAM_MEMBERS = {
        "Core Systems": ["Clayton Lopes", "Rita Rodrigues", "Filipe Galego", "Paula Silva", "José Pereira"],
        "Helpdesk": ["Filipe Abreu", "Miguel Ribeiro", "Alexandre Rodrigues"],
        "Retail Systems": ["Vitor.Pereira", "Marisa Moreira", "Sandra Gomes"],
        "Digital": ["Sandra Gomes", "Vitor Silva", "Diogo Oliveira"],
        "Systems Administration and Network": ["Alexandre Rodrigues"],
        "Business Intelligence": ["Mariana Pinto"],
        "Development": ["Joao.Pinheiro", "Pedro Silva"]
    };

    const JIRA_SUPPLIERS = [
        "ABACO", "ABAP", "ADYEN", "Axians", "BIT", "Bizdirect", "Bloomreach", "Canon", "Cegid", "Centric", "Claranet", "Cycleon", "DCP", "Decunify", "Deepidoo", "Deloitte", "Devscope", "DHL", "DILAX", "DIMEP", "DPD", "DSA", "Evolutive", "Google", "INASE", "Indra", "INETUM", "Inside", "Konica Minolta", "Lenovo", "MCube", "Microsoft", "Milestone", "Millenium", "Mirame", "Movistar", "Neogrid", "NOS", "OMS", "Orbcom", "OSF", "Outsystems", "Pamafe", "Paypal", "Planet", "Redicom", "RHPro", "S21", "Sales Force", "SAP", "Saphety", "SBX", "SEUR", "SIBS", "SISQUAL", "Splio", "Suporte Fashion", "Suporte Losan", "Suporte Salsa", "Tlantic", "Valantic", "Vodafone", "Winprovit Field", "Zetes"
    ];

    function setKpiCardFilter(filter) {
        if (filter === 'total') {
            activeKpiCardFilter = null;
        } else if (activeKpiCardFilter === filter) {
            activeKpiCardFilter = null;
        } else {
            activeKpiCardFilter = filter;
        }
        updateKpiCardHighlight();
        filterAndRenderJiraTickets();
    }

    function resetJiraFilters(rerender = false) {
        const stateSelect = document.getElementById('jira-filter-state');
        if (stateSelect) stateSelect.value = 'open';

        const jiraFilters = [
            'jira-filter-team',
            'jira-filter-stream',
            'jira-filter-ticket-type',
            'jira-filter-priority',
            'jira-filter-assignee',
            'jira-filter-creator',
            'jira-filter-process',
            'jira-filter-supplier'
        ];
        jiraFilters.forEach(id => {
            const el = document.getElementById(id);
            if (el) el.value = '';
        });

        const filterKey = document.getElementById('jira-filter-key');
        if (filterKey) filterKey.value = '';

        const searchInput = document.getElementById('jira-search-input');
        if (searchInput) searchInput.value = '';

        jiraSortColumn = null;
        jiraSortAscending = true;
        activeKpiCardFilter = null;
        updateKpiCardHighlight();

        if (rerender) {
            filterAndRenderJiraTickets();
        }
    }

    function updateKpiCardHighlight() {
        const cardIds = {
            'total': 'jira-card-total',
            'today': 'jira-card-today',
            'review': 'jira-card-review',
            'wip': 'jira-card-wip',
            'waiting-customer': 'jira-card-waiting-customer',
            'waiting-support': 'jira-card-waiting-support',
            'incidents': 'jira-card-incidents',
            'unassigned': 'jira-card-unassigned',
            'sla-breached': 'jira-card-sla-breached'
        };

        for (const [filter, id] of Object.entries(cardIds)) {
            const el = document.getElementById(id);
            if (el) {
                if ((filter === 'total' && activeKpiCardFilter === null) || activeKpiCardFilter === filter) {
                    el.classList.add('active-filter');
                } else {
                    el.classList.remove('active-filter');
                }
            }
        }
    }

    async function updateTicketAssignee(key, newAssignee) {
        try {
            const res = await fetch(`/api/jira/tickets/${encodeURIComponent(key)}/assign`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ assignee: newAssignee })
            });
            if (res.ok) {
                const data = await res.json();
                
                // Update local list
                const ticket = jiraTickets.find(t => t.key === key);
                if (ticket) {
                    ticket.assignee = newAssignee;
                }
                
                // Show notification toast
                if (data.jira_updated) {
                    showToast(`Responsável do ticket ${key} atualizado no JIRA para "${newAssignee || 'Sem responsável'}"!`, 'success');
                } else {
                    showToast(`Responsável do ticket ${key} atualizado localmente para "${newAssignee || 'Sem responsável'}".`, 'info');
                }
                
                // Refresh JIRA KPI metrics and rendering
                filterAndRenderJiraTickets();
            } else {
                showToast('Erro ao atualizar o responsável.', 'error');
            }
        } catch (err) {
            console.error(err);
            showToast('Erro ao comunicar com o servidor.', 'error');
        }
    }

    async function updateTicketType(key, newType, selectEl) {
        try {
            const res = await fetch(`/api/jira/tickets/${encodeURIComponent(key)}/type`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ ticket_type: newType })
            });
            if (res.ok) {
                const data = await res.json();
                
                // Update local list
                const ticket = jiraTickets.find(t => t.key === key);
                if (ticket) {
                    ticket.ticket_type = newType;
                }
                
                // Show notification toast
                if (data.jira_updated) {
                    showToast(`Tipo do ticket ${key} atualizado no JIRA para "${newType || '-'}"!`, 'success');
                } else {
                    showToast(`Tipo do ticket ${key} atualizado localmente para "${newType || '-'}".`, 'info');
                }
                
                // Update select element background/style dynamically
                if (newType.toLowerCase() === 'incident') {
                    selectEl.classList.add('is-incident');
                } else {
                    selectEl.classList.remove('is-incident');
                }

                // Refresh JIRA KPI metrics and rendering
                filterAndRenderJiraTickets();
            } else {
                showToast('Erro ao atualizar o tipo do ticket.', 'error');
            }
        } catch (err) {
            console.error(err);
            showToast('Erro ao comunicar com o servidor.', 'error');
        }
    }

    async function updateTicketSupplier(key, newSupplier) {
        try {
            const res = await fetch(`/api/jira/tickets/${encodeURIComponent(key)}/supplier`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ supplier: newSupplier })
            });
            if (res.ok) {
                const data = await res.json();
                
                // Update local list
                const ticket = jiraTickets.find(t => t.key === key);
                if (ticket) {
                    ticket.supplier = newSupplier;
                }
                
                // Show notification toast
                if (data.jira_updated) {
                    showToast(`Supplier do ticket ${key} atualizado no JIRA para "${newSupplier || 'Sem supplier'}"!`, 'success');
                } else {
                    showToast(`Supplier do ticket ${key} atualizado localmente para "${newSupplier || 'Sem supplier'}".`, 'info');
                }
                
                // Refresh JIRA KPI metrics and rendering
                filterAndRenderJiraTickets();
            } else {
                showToast('Erro ao atualizar o supplier.', 'error');
            }
        } catch (err) {
            console.error(err);
            showToast('Erro ao comunicar com o servidor.', 'error');
        }
    }

    async function loadTransitionsForSelect(ticketKey, selectEl) {
        if (selectEl.dataset.loaded === 'true' || selectEl.dataset.loading === 'true') {
            return;
        }
        
        selectEl.dataset.loading = 'true';
        const loadingOpt = document.createElement('option');
        loadingOpt.value = "";
        loadingOpt.disabled = true;
        loadingOpt.text = "A carregar transições...";
        selectEl.appendChild(loadingOpt);
        
        try {
            const res = await fetch(`/api/jira/tickets/${encodeURIComponent(ticketKey)}/transitions`);
            if (!res.ok) throw new Error();
            const data = await res.json();
            const transitions = data.transitions || [];
            
            const currentText = selectEl.options[0]?.text || selectEl.value;
            selectEl.innerHTML = '';
            
            const currentOpt = document.createElement('option');
            currentOpt.value = "";
            currentOpt.text = currentText;
            currentOpt.selected = true;
            selectEl.appendChild(currentOpt);
            
            transitions.forEach(t => {
                const opt = document.createElement('option');
                opt.value = `${t.id}|${t.name}`;
                opt.text = t.name;
                opt.style.background = "#ffffff";
                opt.style.color = "#334155";
                opt.style.textTransform = "uppercase";
                opt.style.fontWeight = "bold";
                selectEl.appendChild(opt);
            });
            
            selectEl.dataset.loaded = 'true';
        } catch (err) {
            console.error('Error loading transitions:', err);
            if (loadingOpt.parentNode) {
                selectEl.removeChild(loadingOpt);
            }
        } finally {
            selectEl.dataset.loading = 'false';
        }
    }

    // Works both via event delegation (no args) and direct call (with args)
    let jiraDeferredAutoRefresh = false;

    function hasOpenJiraReplyPanel() {
        return Boolean(document.querySelector('.reply-expand-panel.open'));
    }

    function toggleReplyExpand(ticketKey, expandId) {
        const panel = document.getElementById(expandId);
        const link  = document.getElementById('summary-link-' + ticketKey.replace(/[^a-z0-9]/gi, '-'));
        if (!panel) return;
        const isOpen = panel.classList.toggle('open');
        if (link) link.classList.toggle('expanded', isOpen);
        if (!isOpen && !hasOpenJiraReplyPanel() && jiraDeferredAutoRefresh) {
            jiraDeferredAutoRefresh = false;
            loadJiraTickets(true);
        }
    }

    async function saveReplyComment(ticketKey, expandId) {
        const textarea = document.getElementById('reply-text-' + expandId);
        const saveBtn  = document.querySelector(`.js-reply-save[data-expand-id="${expandId}"]`);
        const commentText = textarea ? textarea.value.trim() : '';

        if (!commentText) {
            if (textarea) {
                textarea.classList.add('field-error');
                textarea.focus();
                textarea.addEventListener('input', function onInput() {
                    textarea.classList.remove('field-error');
                    textarea.removeEventListener('input', onInput);
                }, { once: true });
            }
            showToast('⚠️ Escreva um comentário antes de guardar.', 'warning');
            return;
        }

        if (saveBtn) { saveBtn.disabled = true; saveBtn.textContent = 'A guardar...'; }

        try {
            const res = await fetch('/api/jira/tickets/' + encodeURIComponent(ticketKey) + '/comment', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ comment: commentText })
            });
            if (res.ok) {
                const data = await res.json();
                if (data.jira_updated) {
                    showToast('💬 Comentário guardado no JIRA com sucesso!', 'success');
                } else {
                    showToast('💬 Comentário guardado localmente (JIRA não sincronizado).', 'info');
                }
                // Limpar e fechar
                if (textarea) textarea.value = '';
                toggleReplyExpand(ticketKey, expandId);
            } else {
                const err = await res.json().catch(() => ({}));
                showToast('❌ Erro ao guardar comentário: ' + (err.detail || res.statusText), 'error');
            }
        } catch (e) {
            console.error('saveReplyComment error:', e);
            showToast('❌ Erro ao comunicar com o servidor.', 'error');
        } finally {
            if (saveBtn) {
                saveBtn.disabled = false;
                saveBtn.innerHTML = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg> Guardar comentário';
            }
        }
    }

    async function handleStatusChange(ticketKey, selectEl) {
        const val = selectEl.value;
        if (!val) return;
        
        const [transitionId, statusName] = val.split('|');
        if (!transitionId || !statusName) return;

        // ── Mandatory comment when resolving ─────────────────────
        const isResolved = statusName.toLowerCase().includes('resolv') ||
                           statusName.toLowerCase().includes('resolved') ||
                           statusName.toLowerCase() === 'done';
        if (isResolved) {
            const safeKey   = ticketKey.replace(/[^a-z0-9]/gi, '-');
            const expandId  = `reply-expand-${safeKey}`;
            const textarea  = document.getElementById(`reply-text-${expandId}`);
            const errorMsg  = document.getElementById(`reply-error-${expandId}`);
            const badge     = document.getElementById(`reply-required-badge-${expandId}`);
            const panel     = document.getElementById(expandId);
            const link      = document.getElementById(`summary-link-${safeKey}`);

            if (!textarea || !textarea.value.trim()) {
                // Open expand panel & highlight error
                if (panel && !panel.classList.contains('open')) {
                    panel.classList.add('open');
                    if (link) link.classList.add('expanded');
                }
                if (textarea) {
                    textarea.classList.add('field-error');
                    textarea.focus();
                    textarea.addEventListener('input', function onInput() {
                        if (textarea.value.trim()) {
                            textarea.classList.remove('field-error');
                            if (errorMsg) errorMsg.classList.remove('visible');
                            textarea.removeEventListener('input', onInput);
                        }
                    }, { once: false });
                }
                if (errorMsg) errorMsg.classList.add('visible');
                if (badge)    badge.style.display = '';
                // Reset select back to current status
                selectEl.value = '';
                showToast('⚠️ Preencha o campo "Reply to customer" antes de resolver o ticket.', 'warning');
                return;
            }
        }
        // ─────────────────────────────────────────────────────────
        
        selectEl.disabled = true;
        
        try {
            const res = await fetch(`/api/jira/tickets/${encodeURIComponent(ticketKey)}/transition`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ transition_id: transitionId, status_name: statusName })
            });
            if (res.ok) {
                const data = await res.json();
                
                const ticket = jiraTickets.find(t => t.key === ticketKey);
                if (ticket) {
                    ticket.status = statusName;
                }
                
                if (data.jira_updated) {
                    showToast(`Estado do ticket ${ticketKey} atualizado no JIRA para "${statusName}"!`, 'success');
                } else {
                    showToast(`Estado do ticket ${ticketKey} atualizado localmente para "${statusName}".`, 'info');
                }

                // ── Guardar comentário Reply to customer se preenchido ──
                const safeKeyComment   = ticketKey.replace(/[^a-z0-9]/gi, '-');
                const expandIdComment  = `reply-expand-${safeKeyComment}`;
                const textareaComment  = document.getElementById(`reply-text-${expandIdComment}`);
                const panelComment     = document.getElementById(expandIdComment);
                const linkComment      = document.getElementById(`summary-link-${safeKeyComment}`);
                const commentText      = textareaComment ? textareaComment.value.trim() : '';

                if (commentText) {
                    try {
                        const commentRes = await fetch(`/api/jira/tickets/${encodeURIComponent(ticketKey)}/comment`, {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify({ comment: commentText })
                        });
                        if (commentRes.ok) {
                            const commentData = await commentRes.json();
                            if (commentData.jira_updated) {
                                showToast(`💬 Comentário "Reply to customer" guardado no JIRA para ${ticketKey}!`, 'success');
                            } else {
                                showToast(`💬 Comentário guardado localmente (JIRA não sincronizado).`, 'info');
                            }
                        } else {
                            showToast(`⚠️ Erro ao guardar comentário no JIRA.`, 'warning');
                        }
                    } catch (commentErr) {
                        console.error('Erro ao guardar comentário:', commentErr);
                        showToast(`⚠️ Erro ao comunicar comentário com o servidor.`, 'warning');
                    }

                    // Limpar textarea e fechar painel
                    if (textareaComment) textareaComment.value = '';
                    if (panelComment && panelComment.classList.contains('open')) {
                        panelComment.classList.remove('open');
                        if (linkComment) linkComment.classList.remove('expanded');
                    }
                }
                // ─────────────────────────────────────────────────────

                filterAndRenderJiraTickets();
            } else {
                showToast('Erro ao transicionar o estado do ticket.', 'error');
                filterAndRenderJiraTickets();
            }
        } catch (err) {
            console.error(err);
            showToast('Erro ao comunicar com o servidor.', 'error');
            filterAndRenderJiraTickets();
        }
    }

    function showToast(message, type = 'success') {
        const toast = document.createElement('div');
        toast.style.position = 'fixed';
        toast.style.bottom = '24px';
        toast.style.right = '24px';
        toast.style.padding = '12px 24px';
        toast.style.borderRadius = '12px';
        toast.style.fontSize = '13px';
        toast.style.fontWeight = '600';
        toast.style.zIndex = '9999';
        toast.style.boxShadow = '0 10px 25px rgba(0,0,0,0.15)';
        toast.style.display = 'flex';
        toast.style.alignItems = 'center';
        toast.style.gap = '8px';
        toast.style.transition = 'all 0.3s cubic-bezier(0.4, 0, 0.2, 1)';
        toast.style.transform = 'translateY(100px)';
        toast.style.opacity = '0';
        
        let bg = 'var(--primary)';
        let icon = 'ℹ️';
        if (type === 'success') {
            bg = 'var(--success)';
            icon = '✅';
        } else if (type === 'error') {
            bg = 'var(--danger)';
            icon = '❌';
        } else if (type === 'warning') {
            bg = 'var(--warning)';
            icon = '⚠️';
        }
        
        toast.style.backgroundColor = bg;
        toast.style.color = 'white';
        toast.innerHTML = `<span>${icon}</span> <span>${message}</span>`;
        
        document.body.appendChild(toast);
        
        setTimeout(() => {
            toast.style.transform = 'translateY(0)';
            toast.style.opacity = '1';
        }, 10);
        
        setTimeout(() => {
            toast.style.transform = 'translateY(100px)';
            toast.style.opacity = '0';
            setTimeout(() => toast.remove(), 300);
        }, 4000);
    }

    function setJiraSort(column) {
        if (jiraSortColumn === column) {
            jiraSortAscending = !jiraSortAscending;
        } else {
            jiraSortColumn = column;
            jiraSortAscending = true;
        }
        
        const columns = ['key', 'summary', 'status', 'project', 'team', 'stream', 'ticket_type', 'priority', 'time_to_resolution', 'created_at', 'updated_at', 'creator', 'assignee', 'process', 'supplier'];
        columns.forEach(col => {
            const iconEl = document.getElementById(`sort-icon-${col}`);
            if (iconEl) {
                if (col === jiraSortColumn) {
                    iconEl.innerHTML = jiraSortAscending ? '▲' : '▼';
                    iconEl.style.opacity = '1';
                    iconEl.style.color = 'var(--primary)';
                } else {
                    iconEl.innerHTML = '↕';
                    iconEl.style.opacity = '0.5';
                    iconEl.style.color = '';
                }
            }
        });
        
        filterAndRenderJiraTickets();
    }

    // --- Histórico View and Search Logic ---
    let historyJobs = [];

    async function loadHistoryJobs() {
        const tbody = document.getElementById('history-jobs-table-body');
        if (!tbody) return;

        tbody.innerHTML = `
            <tr>
                <td colspan="6" style="padding: 40px; text-align: center; color: var(--text-secondary);">
                    <div style="font-size: 24px; animation: pulse-opacity 1.5s infinite; display: inline-block;">⏳</div>
                    <p style="margin-top: 8px;">A carregar histórico...</p>
                </td>
            </tr>
        `;

        try {
            const res = await fetch('/api/jobs?include_archived=true&limit=100');
            if (!res.ok) throw new Error('Falha ao carregar histórico');
            const data = await res.json();
            historyJobs = (data.jobs || []).filter(j => j.is_archived);
            filterAndRenderHistoryJobs();
        } catch (err) {
            tbody.innerHTML = `
                <tr>
                    <td colspan="6" style="padding: 40px; text-align: center; color: var(--danger);">
                        ❌ Erro ao carregar histórico: ${err.message}
                    </td>
                </tr>
            `;
        }
    }

    function filterAndRenderHistoryJobs() {
        const tbody = document.getElementById('history-jobs-table-body');
        const query = document.getElementById('history-search-input').value.toLowerCase().trim();
        if (!tbody) return;

        const filtered = historyJobs.filter(job => {
            const proc = job.params ? (job.params.subprocesso || job.params.processo || job.task) : job.task;
            const env = job.ambiente || job.params?.ambiente || 'DEV';
            return job.id.toLowerCase().includes(query) || proc.toLowerCase().includes(query) || env.toLowerCase().includes(query);
        });

        if (filtered.length === 0) {
            tbody.innerHTML = `
                <tr>
                    <td colspan="6" style="padding: 40px; text-align: center; color: var(--text-secondary);">
                        Nenhum job arquivado encontrado.
                    </td>
                </tr>
            `;
            return;
        }

        tbody.innerHTML = filtered.map(job => {
            const shortId = job.id.substring(0, 8);
            const dateStr = new Date(job.created_at).toLocaleString('pt-PT', { 
                day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit'
            });
            
            const proc = job.params ? (job.params.subprocesso || job.params.processo || job.task) : job.task;
            const env = job.ambiente || job.params?.ambiente || 'DEV';
            
            let badgeClass = '';
            let badgeText = job.state;
            if (job.state === 'running') { badgeClass = 'running'; badgeText = 'executando'; }
            else if (job.state === 'pending') { badgeClass = 'pending'; badgeText = 'pendente'; }
            else if (job.state === 'succeeded') { badgeClass = 'success'; badgeText = 'sucesso'; }
            else if (job.state === 'failed') { badgeClass = 'failed'; badgeText = 'erro'; }

            return `
                <tr class="kpi-table-row">
                    <td style="padding: 14px 16px; font-family: monospace; font-weight: bold; color: var(--text-secondary);">#${shortId}</td>
                    <td style="padding: 14px 16px; white-space: nowrap;">${dateStr}</td>
                    <td style="padding: 14px 16px; font-weight: 600; color: var(--text-primary); max-width: 250px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;" title="${escapeHtml(proc)}">${escapeHtml(proc)}</td>
                    <td style="padding: 14px 16px;">
                        <span style="font-size: 11px; font-weight: bold; padding: 2px 6px; background: rgba(0,0,0,0.03); border: 1px solid var(--border-color); border-radius: 4px;">${escapeHtml(env)}</span>
                    </td>
                    <td style="padding: 14px 16px;">
                        <span class="badge ${badgeClass}">${badgeText}</span>
                    </td>
                    <td style="padding: 14px 16px; text-align: center; white-space: nowrap;">
                        <button class="btn btn-primary" style="padding: 4px 10px; font-size: 11px; border-radius: 6px;" onclick="focusArchivedJobAndSwitch('${job.id}')">🔍 Focar</button>
                        <button class="btn btn-danger" style="padding: 4px 10px; font-size: 11px; border-radius: 6px; margin-left: 6px;" onclick="deleteJobFromDb('${job.id}')">🗑️ Eliminar</button>
                    </td>
                </tr>
            `;
        }).join('');
    }

    async function focusArchivedJobAndSwitch(jobId) {
        let job = allJobs.find(j => j.id === jobId);
        if (!job) {
            try {
                const res = await fetch(`/api/jobs/${encodeURIComponent(jobId)}`);
                if (res.ok) {
                    const data = await res.json();
                    if (data) {
                        allJobs.push(data);
                    }
                }
            } catch (err) {
                console.error("Erro ao carregar detalhes do job arquivado:", err);
            }
        }
        activeJobId = jobId;
        switchView('visao-geral');
        renderQueue();
    }

    async function deleteJobFromDb(jobId) {
        if (!confirm('Deseja eliminar permanentemente este job da base de dados? Esta ação não pode ser desfeita.')) {
            return;
        }
        try {
            const res = await fetch(`/api/jobs/${encodeURIComponent(jobId)}`, { method: 'DELETE' });
            if (res.ok) {
                allJobs = allJobs.filter(j => j.id !== jobId);
                if (activeJobId === jobId) {
                    activeJobId = null;
                }
                await loadHistoryJobs();
            } else {
                alert('Erro ao eliminar o job.');
            }
        } catch(e) {
            console.error('Erro de rede ao eliminar:', e);
            alert('Erro de rede ao eliminar o job.');
        }
    }

    function switchView(viewName) {
        // 1. Remove active class from all nav items
        document.querySelectorAll('.nav-menu .nav-item').forEach(item => {
            item.classList.remove('active');
        });

        // 2. Set active class and toggle views
        const visaoGeralView = document.getElementById('view-visao-geral');
        const agentSalsaItView = document.getElementById('view-agent-salsa-it');
        const sapDebuggerView = document.getElementById('view-sap-debugger');
        if (sapDebuggerView) sapDebuggerView.style.display = 'none';
        const jiraView = document.getElementById('view-jira');
        const historicoView = document.getElementById('view-historico');
        const headerTitle = document.querySelector('.top-header .header-titles h2');
        const headerSub = document.querySelector('.top-header .header-titles p');
        const jiraSyncWrapper = document.getElementById('jira-sync-wrapper');
        const refreshBtn = document.getElementById('refresh-button');
        const newJobBtn = document.getElementById('new-job-btn');

        if (viewName === 'visao-geral') {
            document.getElementById('nav-item-visao-geral').classList.add('active');
            visaoGeralView.style.display = 'flex';
            jiraView.style.display = 'none';
            if (agentSalsaItView) agentSalsaItView.style.display = 'none';
            if (historicoView) historicoView.style.display = 'none';
            if (headerTitle) headerTitle.textContent = 'Cockpit SAP Script';
            if (headerSub) headerSub.textContent = 'Monitorização moderna dos workers, jobs e logs SAP GUI Scripting.';
            if (jiraSyncWrapper) jiraSyncWrapper.style.display = 'none';
            if (refreshBtn) refreshBtn.style.display = 'inline-flex';
            if (newJobBtn) newJobBtn.style.display = 'inline-flex';
        } else if (viewName === 'jira') {
            document.getElementById('nav-item-jira').classList.add('active');
            visaoGeralView.style.display = 'none';
            jiraView.style.display = 'flex';
            const dashView = document.getElementById('view-jira-dashboard');
            if (dashView) dashView.style.display = 'none';
            const twrapper = document.getElementById('view-jira-tickets-wrapper');
            if (twrapper) twrapper.style.display = 'flex';
            if (agentSalsaItView) agentSalsaItView.style.display = 'none';
            if (historicoView) historicoView.style.display = 'none';
            if (headerTitle) headerTitle.textContent = 'Fila de Tickets';
            if (headerSub) headerSub.textContent = 'Tickets em aberto e sincronização automática.';
            if (jiraSyncWrapper) jiraSyncWrapper.style.display = 'inline-flex';
            if (refreshBtn) refreshBtn.style.display = 'none';
            if (newJobBtn) newJobBtn.style.display = 'none';
            resetJiraFilters(false);
            loadJiraTickets();
        } else if (viewName === 'jira-dashboard') {
            const navItem = document.getElementById('nav-item-jira-dashboard');
            if (navItem) navItem.classList.add('active');
            visaoGeralView.style.display = 'none';
            jiraView.style.display = 'flex';
            const dashView = document.getElementById('view-jira-dashboard');
            if (dashView) dashView.style.display = 'flex';
            if (agentSalsaItView) agentSalsaItView.style.display = 'none';
            if (historicoView) historicoView.style.display = 'none';
            if (headerTitle) headerTitle.textContent = 'Dashboard de Tickets';
            if (headerSub) headerSub.textContent = 'Visão gráfica e analítica dos tickets de suporte.';
            if (jiraSyncWrapper) jiraSyncWrapper.style.display = 'none';
            if (refreshBtn) refreshBtn.style.display = 'none';
            if (newJobBtn) newJobBtn.style.display = 'none';
            // Refresh the backing ticket list so the dashboard stays in sync.
            loadJiraTickets(true).then(() => applyDashFilters());
        } else if (viewName === 'historico') {
            const navItem = document.getElementById('nav-item-historico');
            if (navItem) navItem.classList.add('active');
            visaoGeralView.style.display = 'none';
            jiraView.style.display = 'none';
            if (agentSalsaItView) agentSalsaItView.style.display = 'none';
            const dashView = document.getElementById('view-jira-dashboard');
            if (dashView) dashView.style.display = 'none';
            if (historicoView) historicoView.style.display = 'flex';
            if (headerTitle) headerTitle.textContent = 'Histórico de Jobs Arquivados';
            if (headerSub) headerSub.textContent = 'Visualização e gestão de rotinas antigas e arquivadas.';
            if (jiraSyncWrapper) jiraSyncWrapper.style.display = 'none';
            if (refreshBtn) refreshBtn.style.display = 'none';
            if (newJobBtn) newJobBtn.style.display = 'none';
            loadHistoryJobs();
        } else if (viewName === 'definicoes') {
            const navItem = document.getElementById('nav-item-definicoes');
            if (navItem) navItem.classList.add('active');
            visaoGeralView.style.display = 'none';
            jiraView.style.display = 'flex';
            const dashView = document.getElementById('view-jira-dashboard');
            if (dashView) dashView.style.display = 'none';
            const twrapper = document.getElementById('view-jira-tickets-wrapper');
            if (twrapper) twrapper.style.display = 'none';
            if (agentSalsaItView) agentSalsaItView.style.display = 'none';
            if (historicoView) historicoView.style.display = 'none';
            const defView = document.getElementById('view-definicoes');
            if (defView) defView.style.display = 'flex';
            if (headerTitle) headerTitle.textContent = 'Definições';
            if (headerSub) headerSub.textContent = 'Parâmetros de contexto para o Agente SAP.';
            if (jiraSyncWrapper) jiraSyncWrapper.style.display = 'none';
            if (refreshBtn) refreshBtn.style.display = 'none';
            if (newJobBtn) newJobBtn.style.display = 'none';
            defLoadRules();
        } else if (viewName === 'agent-salsa-it') {
            const navItem = document.getElementById('nav-item-agent-salsa-it');
            if (navItem) navItem.classList.add('active');
            visaoGeralView.style.display = 'none';
            jiraView.style.display = 'none';
            if (agentSalsaItView) agentSalsaItView.style.display = 'flex';
            if (historicoView) historicoView.style.display = 'none';
            const dashView = document.getElementById('view-jira-dashboard');
            if (dashView) dashView.style.display = 'none';
            const twrapper = document.getElementById('view-jira-tickets-wrapper');
            if (twrapper) twrapper.style.display = 'none';
            const defView = document.getElementById('view-definicoes');
            if (defView) defView.style.display = 'none';
            if (headerTitle) headerTitle.textContent = 'Agente Salsa IT';
            if (headerSub) headerSub.textContent = 'Assistente operacional para processos SAP.';
            if (jiraSyncWrapper) jiraSyncWrapper.style.display = 'none';
            if (refreshBtn) refreshBtn.style.display = 'none';
            if (newJobBtn) newJobBtn.style.display = 'none';
            asiInitChat();
        } else if (viewName === 'sap-debugger') {
            const navItem = document.getElementById('nav-item-sap-debugger');
            if (navItem) navItem.classList.add('active');
            visaoGeralView.style.display = 'none';
            jiraView.style.display = 'none';
            if (agentSalsaItView) agentSalsaItView.style.display = 'none';
            if (historicoView) historicoView.style.display = 'none';
            const dashView = document.getElementById('view-jira-dashboard');
            if (dashView) dashView.style.display = 'none';
            const twrapper = document.getElementById('view-jira-tickets-wrapper');
            if (twrapper) twrapper.style.display = 'none';
            const defView = document.getElementById('view-definicoes');
            if (defView) defView.style.display = 'none';
            if (sapDebuggerView) sapDebuggerView.style.display = 'flex';
            if (headerTitle) headerTitle.textContent = 'SAP AI Debugger';
            if (headerSub) headerSub.textContent = 'Investigações autónomas, aprovações humanas e auditoria SAP.';
            if (jiraSyncWrapper) jiraSyncWrapper.style.display = 'none';
            if (refreshBtn) refreshBtn.style.display = 'none';
            if (newJobBtn) newJobBtn.style.display = 'none';
            if (typeof window.refreshSapDebuggerAll === 'function') {
                window.refreshSapDebuggerAll();
            }
        }
    }

    const initialSelectOptions = {};
    const staticFilterIds = [
        'jira-filter-team',
        'jira-filter-stream',
        'jira-filter-ticket-type',
        'jira-filter-priority'
    ];
    staticFilterIds.forEach(id => {
        const el = document.getElementById(id);
        if (el) {
            initialSelectOptions[id] = Array.from(el.options).map(opt => ({
                value: opt.value,
                text: opt.textContent
            }));
        }
    });

    function populateAllDropdownsFaceted(allTickets) {
        if (!jiraTeamDefaultApplied) {
            jiraTeamDefaultApplied = true;
            const teamSel = document.getElementById('jira-filter-team');
            if (teamSel && Array.from(teamSel.options).some(o => o.value === 'Core Systems')) {
                teamSel.value = 'Core Systems';
            }
        }
        const fields = {
            'jira-filter-team': { key: 'team', defaultText: 'Todas as equipas', isStatic: true },
            'jira-filter-stream': { key: 'stream', defaultText: 'Todos os streams', isStatic: true },
            'jira-filter-ticket-type': { key: 'ticket_type', defaultText: 'Todos os tipos', isStatic: true },
            'jira-filter-priority': { key: 'priority', defaultText: 'Todas as prioridades', isStatic: true },
            'jira-filter-process': { key: 'process', defaultText: 'Todos os processos' },
            'jira-filter-supplier': { key: 'supplier', defaultText: 'Todos os suppliers' },
            'jira-filter-assignee': { key: 'assignee', defaultText: 'Todos os responsáveis' },
            'jira-filter-creator': { key: 'creator', defaultText: 'Todos os criadores' }
        };

        // Read current filter values
        const currentValues = {};
        for (const id of Object.keys(fields)) {
            currentValues[id] = document.getElementById(id)?.value || '';
        }
        const valKey = (document.getElementById('jira-filter-key')?.value || '').toLowerCase().trim();
        const query = (document.getElementById('jira-search-input')?.value || '').toLowerCase().trim();

        // For each filter dropdown
        for (const [id, config] of Object.entries(fields)) {
            const selectEl = document.getElementById(id);
            if (!selectEl) continue;

            const prevValue = selectEl.value;

            // Filter tickets using all other criteria EXCEPT current select field
            const filteredTickets = allTickets.filter(t => {
                if (valKey && (!t.key || !t.key.toLowerCase().includes(valKey))) return false;
                if (query && (!t.summary || !t.summary.toLowerCase().includes(query))) return false;

                for (const [otherId, otherConfig] of Object.entries(fields)) {
                    if (otherId === id) continue; // skip current field
                    const val = currentValues[otherId];
                    if (val && t[otherConfig.key] !== val) return false;
                }
                return true;
            });

            // Extract unique values present in the filtered subset
            let presentValues = new Set(
                filteredTickets.map(t => t[config.key]).filter(v => v && String(v).trim() !== "")
            );
            if (config.key === 'assignee') {
                const activeTeamFilter = currentValues['jira-filter-team'];
                if (activeTeamFilter && TEAM_MEMBERS[activeTeamFilter]) {
                    // Keep present assignees for this team, and add all predefined members of this specific team
                    const teamMembers = TEAM_MEMBERS[activeTeamFilter];
                    teamMembers.forEach(val => presentValues.add(val));
                } else {
                    // No team filter is active, show all present assignees, and make sure Clayton Lopes is there
                    presentValues.add("Clayton Lopes");
                    // Add other known team members from TEAM_MEMBERS to fallback list
                    for (const members of Object.values(TEAM_MEMBERS)) {
                        members.forEach(val => presentValues.add(val));
                    }
                }
            }


            let html = ``;

            if (config.isStatic) {
                // For static select, read from stored initial options and show all options
                const initialOpts = initialSelectOptions[id] || [];
                initialOpts.forEach(opt => {
                    html += `<option value="${escapeHtml(opt.value)}" style="background: #ffffff; color: #334155;">${escapeHtml(opt.text)}</option>`;
                });
            } else {
                // For dynamic select, rebuild from unique values in filtered tickets
                html += `<option value="" style="background: #ffffff; color: #334155;">${config.defaultText}</option>`;
                const sortedVals = Array.from(presentValues).map(v => String(v).trim()).sort((a, b) => a.localeCompare(b));
                sortedVals.forEach(val => {
                    html += `<option value="${escapeHtml(val)}" style="background: #ffffff; color: #334155;">${escapeHtml(val)}</option>`;
                });
            }

            selectEl.innerHTML = html;
            selectEl.value = prevValue; // restore value
        }
    }

    async function loadJiraTickets(silent = false) {
        const tbody = document.getElementById('jira-tickets-table-body');
        if (!tbody) return;

        // Se o filtro de estado for "closed", não carregamos da rota padrão de abertos
        const stateVal = document.getElementById('jira-filter-state')?.value || 'open';
        if (stateVal === 'closed') {
            return;
        }

        // Only show loading spinner on first load; silent mode keeps existing rows visible
        if (!silent) {
            tbody.innerHTML = `
                <tr>
                    <td colspan="14" style="padding: 40px; text-align: center; color: var(--text-secondary);">
                        <div style="font-size: 24px; animation: pulse-opacity 1.5s infinite; display: inline-block;">⏳</div>
                        <p style="margin-top: 8px;">A carregar tickets do JIRA...</p>
                    </td>
                </tr>
            `;
        }

        try {
            const res = await fetch('/api/jira/tickets?limit=50000&exclude_closed=true');
            if (!res.ok) throw new Error('Falha ao carregar tickets');
            const data = await res.json();
            jiraTickets = data.tickets || [];

            filterAndRenderJiraTickets();
            updateKpiCardHighlight();

            // Update last sync timestamp
            const now = new Date();
            const pad = n => String(n).padStart(2, '0');
            const syncText = `${pad(now.getDate())}/${pad(now.getMonth()+1)}/${now.getFullYear()} ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`;
            const el = document.getElementById('jira-last-sync-text');
            if (el) el.textContent = `Última sincronização: ${syncText}`;
        } catch (err) {
            if (!silent) {
                tbody.innerHTML = `
                    <tr>
                        <td colspan="14" style="padding: 40px; text-align: center; color: var(--danger);">
                            ❌ Erro ao carregar tickets: ${err.message}
                        </td>
                    </tr>
                `;
            }
        }
    }

    async function handleJiraStateFilterChange() {
        const stateSelect = document.getElementById('jira-filter-state');
        const stateVal = stateSelect?.value || 'open';
        const teamVal = (document.getElementById('jira-filter-team')?.value || '').trim();
        const assigneeVal = (document.getElementById('jira-filter-assignee')?.value || '').trim();
        const tbody = document.getElementById('jira-tickets-table-body');

        if (stateVal === 'closed') {
            // Regra de segurança: Equipa e Responsável devem estar definidos
            if (!teamVal || teamVal.toLowerCase() === 'todas as equipas' ||
                !assigneeVal || assigneeVal.toLowerCase() === 'todos os responsáveis' || assigneeVal.toLowerCase() === 'todos os responsaveis') {
                
                jiraClosedTickets = [];
                if (tbody) {
                    tbody.innerHTML = `
                        <tr>
                            <td colspan="14" style="padding: 48px 24px; text-align: center; color: var(--text-secondary);">
                                <div style="font-size: 32px; margin-bottom: 12px;">🛡️</div>
                                <h3 style="font-size: 15px; font-weight: 600; color: var(--text-primary); margin-bottom: 6px;">Filtros Obrigatórios para Tickets Concluídos</h3>
                                <p style="font-size: 13px; max-width: 520px; margin: 0 auto; line-height: 1.5;">
                                    Para evitar descarregar muitos dados antigos do Jira, selecione obrigatoriamente uma <strong>Equipa específica</strong> (diferente de "Todas as equipas") e um <strong>Responsável específico</strong> (diferente de "Todos os responsáveis").
                                </p>
                            </td>
                        </tr>
                    `;
                }
                updateJiraKpis([]);
                return;
            }

            // Critérios satisfeitos: buscar tickets concluídos do Jira
            if (tbody) {
                tbody.innerHTML = `
                    <tr>
                        <td colspan="14" style="padding: 40px; text-align: center; color: var(--text-secondary);">
                            <div style="font-size: 24px; animation: pulse-opacity 1.5s infinite; display: inline-block;">⏳</div>
                            <p style="margin-top: 8px;">A pesquisar tickets concluídos no Jira para <strong>${escapeHtml(teamVal)}</strong> / <strong>${escapeHtml(assigneeVal)}</strong>...</p>
                        </td>
                    </tr>
                `;
            }

            try {
                const params = new URLSearchParams({
                    team: teamVal,
                    assignee: assigneeVal,
                    limit: '100'
                });
                const res = await fetch(`/api/jira/tickets/closed?${params.toString()}`);
                if (!res.ok) {
                    const errData = await res.json().catch(() => ({}));
                    throw new Error(errData.detail || `Erro HTTP ${res.status}`);
                }
                const data = await res.json();
                jiraClosedTickets = data.tickets || [];
                filterAndRenderJiraTickets();
                showToast(`Encontrados ${jiraClosedTickets.length} tickets concluídos.`, 'info');
            } catch (err) {
                if (tbody) {
                    tbody.innerHTML = `
                        <tr>
                            <td colspan="14" style="padding: 40px; text-align: center; color: var(--danger);">
                                ❌ Erro ao consultar tickets concluídos: ${escapeHtml(err.message)}
                            </td>
                        </tr>
                    `;
                }
                showToast(`Erro ao pesquisar concluídos: ${err.message}`, 'error');
            }
        } else {
            // Voltou para Em aberto
            jiraClosedTickets = [];
            filterAndRenderJiraTickets();
            if (jiraTickets.length === 0) {
                await loadJiraTickets();
            }
        }
    }

    function filterAndRenderJiraTickets() {
        const tbody = document.getElementById('jira-tickets-table-body');
        if (!tbody) return;

        const normalizeValue = value => String(value ?? '').trim();
        const normalizeValueLower = value => normalizeValue(value).toLowerCase();

        // Build team to assignees map
        const teamAssigneesMap = {};
        for (const [team, members] of Object.entries(TEAM_MEMBERS)) {
            teamAssigneesMap[team] = new Set(members);
        }

        jiraTickets.forEach(t => {
            if (t.team && t.assignee && t.assignee !== 'Sem responsável' && t.assignee.trim() !== '') {
                const team = t.team.trim();
                const assignee = t.assignee.trim();
                if (!teamAssigneesMap[team]) {
                    teamAssigneesMap[team] = new Set();
                }
                teamAssigneesMap[team].add(assignee);
            }
        });
        
        // Build list of unique assignees (fallback)
        const uniqueAssignees = new Set();
        jiraTickets.forEach(t => {
            if (t.assignee && t.assignee !== 'Sem responsável' && t.assignee.trim() !== '') {
                uniqueAssignees.add(t.assignee.trim());
            }
        });
        uniqueAssignees.add("Clayton Lopes");
        for (const members of Object.values(TEAM_MEMBERS)) {
            members.forEach(m => uniqueAssignees.add(m));
        }
        const sortedAssignees = Array.from(uniqueAssignees).sort((a, b) => a.localeCompare(b));

        // 1. Faceted update: refresh dropdown options list based on active filters (only for open tickets to avoid freezing the browser)
        const openTicketsOnly = jiraTickets.filter(t => {
            const s = (t.status || '').toLowerCase().trim();
            return !['done', 'closed', 'concluído', 'resolvido', 'fechado', 'fechada', 'cancelled'].includes(s);
        });
        populateAllDropdownsFaceted(openTicketsOnly);

        // 2. Read values of active filters (which are preserved during populating)
        const valTeam = document.getElementById('jira-filter-team')?.value || '';
        const valStream = document.getElementById('jira-filter-stream')?.value || '';
        const valType = document.getElementById('jira-filter-ticket-type')?.value || '';
        const valPriority = document.getElementById('jira-filter-priority')?.value || '';
        const valAssignee = document.getElementById('jira-filter-assignee')?.value || '';
        const valCreator = document.getElementById('jira-filter-creator')?.value || '';
        const valProcess = document.getElementById('jira-filter-process')?.value || '';
        const valSupplier = document.getElementById('jira-filter-supplier')?.value || '';
        const valKey = (document.getElementById('jira-filter-key')?.value || '').toLowerCase().trim();
        const query = (document.getElementById('jira-search-input')?.value || '').toLowerCase().trim();

        const valState = document.getElementById('jira-filter-state')?.value || 'open';
        const CLOSED_STATUSES = new Set(['done', 'closed', 'concluído', 'resolvido', 'fechado', 'fechada', 'cancelled']);

        const sourceTickets = (valState === 'closed') ? jiraClosedTickets : jiraTickets;

        const filtered = sourceTickets.filter(t => {
            if (valState === 'open') {
                // Excluir sempre tickets fechados/concluídos da fila activa
                if (CLOSED_STATUSES.has(normalizeValueLower(t.status))) return false;
            }

            if (valTeam && normalizeValueLower(t.team) !== normalizeValueLower(valTeam)) return false;
            if (valStream && normalizeValueLower(t.stream) !== normalizeValueLower(valStream)) return false;
            if (valType && normalizeValueLower(t.ticket_type) !== normalizeValueLower(valType)) return false;
            if (valPriority && normalizeValueLower(t.priority) !== normalizeValueLower(valPriority)) return false;
            if (valAssignee && normalizeValueLower(t.assignee) !== normalizeValueLower(valAssignee)) return false;
            if (valCreator && normalizeValueLower(t.creator) !== normalizeValueLower(valCreator)) return false;
            if (valProcess && normalizeValueLower(t.process) !== normalizeValueLower(valProcess)) return false;
            if (valSupplier && normalizeValueLower(t.supplier) !== normalizeValueLower(valSupplier)) return false;
            if (valKey && (!t.key || !normalizeValueLower(t.key).includes(valKey))) return false;
            if (query && (!t.summary || !normalizeValueLower(t.summary).includes(query))) return false;

            // Apply JIRA KPI Card filter
            if (activeKpiCardFilter) {
                const status = (t.status || '').toLowerCase().trim();
                const type = (t.ticket_type || '').toLowerCase().trim();
                const sla = (t.time_to_resolution || '').toLowerCase();

                if (activeKpiCardFilter === 'today') {
                    const now = new Date();
                    const createdDate = new Date(t.created_at);
                    const isToday = createdDate.getDate() === now.getDate() &&
                                    createdDate.getMonth() === now.getMonth() &&
                                    createdDate.getFullYear() === now.getFullYear();
                    if (!isToday) return false;
                }
                if (activeKpiCardFilter === 'review' && status !== 'in review') return false;
                if (activeKpiCardFilter === 'wip' && status !== 'work in progress') return false;
                if (activeKpiCardFilter === 'waiting-customer' && status !== 'waiting for customer') return false;
                if (activeKpiCardFilter === 'waiting-support' && status !== 'waiting for specialized support') return false;
                if (activeKpiCardFilter === 'incidents' && type !== 'incident') return false;
                if (activeKpiCardFilter === 'unassigned') {
                    const isUnassigned = !t.assignee || t.assignee.trim() === "" || t.assignee.toLowerCase() === "sem responsável";
                    if (!isUnassigned) return false;
                }
                if (activeKpiCardFilter === 'sla-breached') {
                    const isSlaBreached = t.time_to_resolution && t.time_to_resolution.toLowerCase().includes("excedido");
                    if (!isSlaBreached) return false;
                }
            }

            return true;
        });

        if (!jiraSortColumn) {
            // Ordenação por defeito: sem responsável primeiro, depois criados mais recentemente primeiro.
            const isUnassignedTicket = t => !t.assignee || String(t.assignee).trim() === '' || String(t.assignee).trim().toLowerCase() === 'sem responsável';
            const createdTs = t => {
                const ts = Date.parse(String(t.created_at || '').replace(/([+-]\d{2})(\d{2})$/, '$1:$2'));
                return Number.isNaN(ts) ? 0 : ts;
            };
            filtered.sort((a, b) =>
                (Number(isUnassignedTicket(b)) - Number(isUnassignedTicket(a))) ||
                (createdTs(b) - createdTs(a)) ||
                String(b.key || '').localeCompare(String(a.key || ''), undefined, { numeric: true, sensitivity: 'base' })
            );
        }

        if (jiraSortColumn) {
            filtered.sort((a, b) => {
                let valA = a[jiraSortColumn] || '';
                let valB = b[jiraSortColumn] || '';
                
                // Case-insensitive string comparison
                valA = String(valA).toLowerCase().trim();
                valB = String(valB).toLowerCase().trim();
                
                // Natural sort for key (like IZ-123 vs IZ-12)
                if (jiraSortColumn === 'key') {
                    return valA.localeCompare(valB, undefined, { numeric: true, sensitivity: 'base' }) * (jiraSortAscending ? 1 : -1);
                }
                
                if (valA < valB) return jiraSortAscending ? -1 : 1;
                if (valA > valB) return jiraSortAscending ? 1 : -1;
                return 0;
            });
        }

        // Não agrupar mais como linhas separadas, vamos usar 'filtered' diretamente
        if (filtered.length === 0) {
            tbody.innerHTML = `
                <tr>
                    <td colspan="14" style="padding: 40px; text-align: center; color: var(--text-secondary);">
                        Nenhum ticket encontrado.
                    </td>
                </tr>
            `;
            updateJiraKpis([]);
            return;
        }

        // Preservar painéis de comentário abertos e respetivo rascunho durante qualquer re-render da tabela.
        const preservedReplyPanels = new Map();
        tbody.querySelectorAll('.reply-expand-panel.open').forEach((panel) => {
            const expandId = panel.id;
            const textarea = document.getElementById('reply-text-' + expandId);
            preservedReplyPanels.set(expandId, {
                text: textarea ? textarea.value : '',
                focused: Boolean(textarea && document.activeElement === textarea),
                selectionStart: textarea ? textarea.selectionStart : null,
                selectionEnd: textarea ? textarea.selectionEnd : null,
            });
        });

        tbody.innerHTML = filtered.map(t => {
            const ticketKey = normalizeValue(t.key);
            const statusLower = normalizeValueLower(t.status);
            let badgeStyle = 'background: rgba(255,255,255,0.05); color: #9ca3af; border: 1px solid rgba(255,255,255,0.1);';
            
            if (statusLower.includes('done') || statusLower.includes('closed') || statusLower.includes('concluído') || statusLower.includes('resolvido')) {
                badgeStyle = 'background: rgba(16, 185, 129, 0.12); color: #10b981; border: 1px solid rgba(16, 185, 129, 0.25);';
            } else if (statusLower.includes('progress') || statusLower.includes('desenvolvimento') || statusLower.includes('review') || statusLower.includes('teste')) {
                badgeStyle = 'background: rgba(59, 130, 246, 0.12); color: #3b82f6; border: 1px solid rgba(59, 130, 246, 0.25);';
            } else if (statusLower.includes('todo') || statusLower.includes('open') || statusLower.includes('aberto') || statusLower.includes('novo')) {
                badgeStyle = 'background: rgba(245, 158, 11, 0.12); color: #f59e0b; border: 1px solid rgba(245, 158, 11, 0.25);';
            }

            const jiraBase = (window.__COCKPIT__ && window.__COCKPIT__.jiraBase) || 'https://salsajeans.atlassian.net';
            const ticketUrl = `${jiraBase}/browse/${ticketKey}`;

            let slaBadge = '<span style="color: #9ca3af;">-</span>';
            if (t.time_to_resolution) {
                const slaLower = t.time_to_resolution.toLowerCase();
                let slaBadgeStyle = 'background: rgba(255,255,255,0.05); color: #9ca3af; border: 1px solid rgba(255,255,255,0.1);';
                if (slaLower.includes('excedido') || slaLower.startsWith('-')) {
                    slaBadgeStyle = 'background: rgba(239, 68, 68, 0.12); color: #ef4444; border: 1px solid rgba(239, 68, 68, 0.25);';
                } else if (slaLower.includes('resolvido')) {
                    slaBadgeStyle = 'background: rgba(16, 185, 129, 0.12); color: #10b981; border: 1px solid rgba(16, 185, 129, 0.25);';
                } else if (slaLower.includes('h') || slaLower.includes('m')) {
                    slaBadgeStyle = 'background: rgba(59, 130, 246, 0.12); color: #3b82f6; border: 1px solid rgba(59, 130, 246, 0.25);';
                }
                slaBadge = `
                    <span style="display: inline-block; padding: 4px 8px; border-radius: 6px; font-size: 11px; font-weight: 600; ${slaBadgeStyle}">
                        ${escapeHtml(t.time_to_resolution)}
                    </span>
                `;
            }

            const expandId = `reply-expand-${ticketKey.replace(/[^a-z0-9]/gi,'-')}`;
            
            // Colocar as chaves linkadas na mesma célula
            let keyDisplay = `<a href="${ticketUrl}" target="_blank" style="color: var(--primary); text-decoration: none; display: inline-flex; align-items: center; gap: 4px;">${escapeHtml(ticketKey)} 🔗</a>`;
            if (t.linked_keys && t.linked_keys.length > 0) {
                const linksHtml = t.linked_keys.map(k => {
                    return `<div style="margin-top: 4px;"><a href="${jiraBase}/browse/${k}" target="_blank" style="color: var(--text-secondary); text-decoration: none; font-size: 0.9em; display: inline-flex; align-items: center; gap: 4px;">↳ ${escapeHtml(k)}</a></div>`;
                }).join('');
                keyDisplay += linksHtml;
            }

            // Check eligibility for Agente Salsa IT:
            // Project IZ, Clayton Lopes as assignee, Eligible processes, not closed
            const isClaytonAssignee = (t.assignee || '').toLowerCase().includes('clayton');
            // Processos elegíveis: mesmos valores por defeito que SALSA_AGENT_PROCESS no backend.
            const salsaEligibleProcesses = ['ca acessos', 'fi extracto cadeias de pesquisa', 'fi outros'];
            const processLower = (t.process || '').toLowerCase().trim();
            const isCaAcessos = salsaEligibleProcesses.some(p => processLower.includes(p)) || processLower.includes('acessos') || processLower === '28790';
            const isIzProject = (ticketKey.startsWith('IZ-') || (t.project || '').toUpperCase().includes('IZ'));
            const isEvolutiveSupplier = String(t.supplier || '').trim().toLowerCase() === 'evolutive';
            const isProjectType = String(t.ticket_type || '').trim().toLowerCase() === 'project';
            const isAbapSupplier = String(t.supplier || '').trim().toLowerCase() === 'abap';
            const hasSapDevLink = Array.isArray(t.linked_keys) && t.linked_keys.some(k => String(k || '').trim().toUpperCase().startsWith('SAP-'));
            const isEligibleSalsaAgent = isClaytonAssignee && isCaAcessos && isIzProject && isEvolutiveSupplier;
            const isEligibleAbapDevCreate = isClaytonAssignee && isIzProject && isProjectType && isAbapSupplier && !hasSapDevLink;

            let salsaAgentBtn = '';
            if (isEligibleSalsaAgent) {
                const isValidSalsaClass = isSalsaClassificationValidForProcess(t.process, t.salsa_classification);
                const salsaBtnBg = isValidSalsaClass
                    ? 'background: linear-gradient(135deg, #6366f1, #4f46e5); box-shadow: 0 2px 5px rgba(99, 102, 241, 0.25);'
                    : 'background: linear-gradient(135deg, #94a3b8, #64748b); box-shadow: 0 2px 5px rgba(100, 116, 139, 0.2);';
                salsaAgentBtn = `
                    <button type="button" class="salsa-agent-btn" 
                            data-ticket-key="${escapeHtml(ticketKey)}"
                            data-ticket-summary="${escapeHtml(t.summary)}"
                            data-salsa-valid="${isValidSalsaClass ? 'true' : 'false'}"
                            onclick="openSalsaDiagnosticModal('${escapeHtml(ticketKey)}', '${escapeHtml(t.summary.replace(/'/g, "\\'"))}')"
                            title="Agente IA: Diagnóstico e pré-classificação passiva (Fase 1)"
                            style="display: inline-flex; align-items: center; gap: 4px; padding: 2px 7px; font-size: 11px; font-weight: 700; border-radius: 6px; ${salsaBtnBg} color: #ffffff; border: none; cursor: pointer; vertical-align: middle; margin-left: 6px; transition: transform 0.15s ease;"
                            onmouseover="this.style.transform='scale(1.05)'"
                            onmouseout="this.style.transform='scale(1)'">
                        <span style="font-size: 11px;">🤖</span>
                        <span>Agente IA</span>
                    </button>
                `;
            } else if (isEligibleAbapDevCreate) {
                salsaAgentBtn = `
                    <button type="button" class="salsa-agent-btn salsa-agent-btn--abap-dev"
                            data-ticket-key="${escapeHtml(ticketKey)}"
                            data-ticket-summary="${escapeHtml(t.summary)}"
                            onclick="openAbapDevTicketModal('${escapeHtml(ticketKey)}', '${escapeHtml(t.summary.replace(/'/g, "\\'"))}')"
                            title="Sem ticket SAP - Desenvolvimento linkado. Clique para criar e linkar no Jira."
                            style="display: inline-flex; align-items: center; gap: 4px; padding: 2px 7px; font-size: 11px; font-weight: 700; border-radius: 6px; background: linear-gradient(135deg, #ef4444, #dc2626); box-shadow: 0 2px 5px rgba(239, 68, 68, 0.3); color: #ffffff; border: none; cursor: pointer; vertical-align: middle; margin-left: 6px; transition: transform 0.15s ease;"
                            onmouseover="this.style.transform='scale(1.05)'"
                            onmouseout="this.style.transform='scale(1)'">
                        <span style="font-size: 11px;">🤖</span>
                        <span>Agente IA</span>
                    </button>
                `;
            }

            return `
                    <tr class="kpi-table-row" id="row-${ticketKey.replace(/[^a-z0-9]/gi,'-')}">
                    <td style="padding: 14px 16px; font-family: monospace; font-weight: bold; white-space: nowrap;">
                        ${keyDisplay}
                    </td>
                    <td style="padding: 14px 16px; color: var(--text-primary); font-weight: 500;">
                        <div style="display: inline-flex; align-items: center; flex-wrap: wrap; gap: 4px;">
                            <a class="summary-link js-reply-toggle" id="summary-link-${ticketKey.replace(/[^a-z0-9]/gi,'-')}" data-key="${ticketKey.replace(/"/g,'&quot;')}" data-expand-id="${expandId}" style="cursor:pointer;">
                                ${escapeHtml(t.summary)}
                                <span class="link-icon">▾</span>
                            </a>
                            ${salsaAgentBtn}
                        </div>
                    </td>
                    <td style="padding: 10px 16px; vertical-align: middle;">
                        <select class="status-cell-select" style="${badgeStyle}" 
                                onfocus="loadTransitionsForSelect('${ticketKey}', this)" 
                                onchange="handleStatusChange('${ticketKey}', this)">
                            <option value="" selected>${escapeHtml(normalizeValue(t.status) || '-')}</option>
                        </select>
                    </td>

                    <td style="padding: 14px 16px; color: var(--text-secondary);">
                        ${t.team ? escapeHtml(t.team) : '<span style="color: #9ca3af;">-</span>'}
                    </td>
                    <td style="padding: 14px 16px; color: var(--text-secondary);">
                        ${t.stream ? escapeHtml(t.stream) : '<span style="color: #9ca3af;">-</span>'}
                    </td>
                    <td style="padding: 10px 16px; vertical-align: middle;">
                        ${(() => {
                            const currentType = t.ticket_type ? t.ticket_type.trim() : "";
                            const ticketTypes = ["Service Request", "Incident", "Project"];
                            const typesSet = new Set(ticketTypes);
                            if (currentType) {
                                typesSet.add(currentType);
                            }
                            const rowTypes = Array.from(typesSet).sort((a, b) => a.localeCompare(b));
                            const typeSelectOptions = rowTypes.map(type => {
                                const selected = (currentType && type.toLowerCase() === currentType.toLowerCase()) ? ' selected' : '';
                                return `<option value="${escapeHtml(type)}"${selected}>${escapeHtml(type)}</option>`;
                            }).join('');
                            
                            const isIncident = currentType.toLowerCase() === 'incident';
                            const selectClass = isIncident ? 'ticket-type-cell-select is-incident' : 'ticket-type-cell-select';
                            return `
                                <select class="${selectClass}" onchange="updateTicketType('${ticketKey}', this.value, this)">
                                    ${typeSelectOptions}
                                </select>
                            `;
                        })()}
                    </td>
                    <td style="padding: 14px 16px; color: var(--text-secondary); white-space: nowrap;">${formatJiraDate(t.created_at)}</td>
                    <td style="padding: 14px 16px; color: var(--text-secondary); white-space: nowrap;">${formatJiraDate(t.updated_at)}</td>
                    <td style="padding: 14px 16px; color: var(--text-secondary);">${escapeHtml(t.creator || '-')}</td>
                    <td style="padding: 10px 16px; vertical-align: middle;">
                        ${(() => {
                            const currentAssignee = t.assignee ? t.assignee.trim() : "";
                            const isNoAssignee = !currentAssignee || currentAssignee === "Sem responsável";
                            
                            // Determine assignees options based on the ticket's team
                            let rowAssignees = [];
                            const ticketTeam = t.team ? t.team.trim() : "";
                            if (ticketTeam && teamAssigneesMap[ticketTeam]) {
                                const teamSet = new Set(teamAssigneesMap[ticketTeam]);
                                if (!isNoAssignee) {
                                    teamSet.add(currentAssignee);
                                }
                                rowAssignees = Array.from(teamSet).sort((a, b) => a.localeCompare(b));
                            } else {
                                rowAssignees = sortedAssignees;
                            }
                            
                            const assigneeSelectOptions = rowAssignees.map(name => {
                                const selected = (!isNoAssignee && name.toLowerCase() === currentAssignee.toLowerCase()) ? ' selected' : '';
                                return `<option value="${escapeHtml(name)}"${selected}>${escapeHtml(name)}</option>`;
                            }).join('');
                            return `
                                <select class="assignee-cell-select" onchange="updateTicketAssignee('${ticketKey}', this.value)">
                                    <option value=""${isNoAssignee ? ' selected' : ''}></option>
                                    ${assigneeSelectOptions}
                                </select>
                            `;
                        })()}
                    </td>
                    <td style="padding: 14px 16px; color: var(--text-secondary);">${escapeHtml(t.process || '-')}</td>
                    <td style="padding: 10px 16px; vertical-align: middle;">
                        ${(() => {
                            const currentSupplier = t.supplier ? t.supplier.trim() : "";
                            const supplierSelectOptions = JIRA_SUPPLIERS.map(sup => {
                                const selected = (currentSupplier && sup.toLowerCase() === currentSupplier.toLowerCase()) ? ' selected' : '';
                                return `<option value="${escapeHtml(sup)}"${selected}>${escapeHtml(sup)}</option>`;
                            }).join('');
                            return `
                                <select class="supplier-cell-select" onchange="updateTicketSupplier('${ticketKey}', this.value)">
                                    <option value=""${!currentSupplier ? ' selected' : ''}></option>
                                    ${supplierSelectOptions}
                                </select>
                            `;
                        })()}
                    </td>
                    <td style="padding: 14px 16px; color: var(--text-secondary); font-weight: 600;">
                        ${t.priority ? escapeHtml(t.priority) : '<span style="color: #9ca3af;">-</span>'}
                    </td>
                    <td style="padding: 14px 16px;">${slaBadge}</td>
                </tr>
                <tr class="reply-expand-row" id="${expandId}-row">
                    <td colspan="14">
                        <div class="reply-expand-panel" id="${expandId}">
                            <div class="reply-expand-inner">
                                <div class="reply-expand-header">
                                    <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#3b82f6" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/></svg>
                                    Adicionar comentário
                                    <div style="display:flex;gap:4px;margin-left:2px;">
                                        <span style="padding:2px 10px;font-size:11px;font-weight:600;border-radius:20px;background:rgba(59,130,246,0.1);color:#3b82f6;border:1px solid rgba(59,130,246,0.2);">Add internal note</span>
                                        <span style="padding:2px 10px;font-size:11px;font-weight:700;border-radius:20px;background:rgba(59,130,246,0.18);color:#3b82f6;border:1px solid rgba(59,130,246,0.35);text-decoration:underline;cursor:default;">Reply to customer</span>
                                    </div>
                                    <span class="badge-required" id="reply-required-badge-${expandId}" style="display:none;">* Obrigatório para Resolved</span>
                                </div>
                                <textarea class="reply-textarea" id="reply-text-${expandId}" placeholder="Escreva a sua resposta ao cliente... (use /ai para sugestões de IA)" rows="3"></textarea>
                                <div class="reply-error-msg" id="reply-error-${expandId}">
                                    <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>
                                    O campo "Reply to customer" é obrigatório quando o status é alterado para <strong style="margin-left:3px;">Resolved</strong>.
                                </div>
                                <div class="reply-actions">
                                    <button class="reply-btn-cancel js-reply-toggle" data-key="${t.key.replace(/"/g,'&quot;')}" data-expand-id="${expandId}">Fechar</button>
                                    <button class="reply-btn-save js-reply-save" data-key="${t.key.replace(/"/g,'&quot;')}" data-expand-id="${expandId}">
                                        <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg>
                                        Guardar comentário
                                    </button>
                                </div>
                            </div>
                        </div>
                    </td>
                </tr>
            `;
        }).join('');
        preservedReplyPanels.forEach((state, expandId) => {
            const panel = document.getElementById(expandId);
            if (!panel) return;
            panel.classList.add('open');
            const safeKey = expandId.replace(/^reply-expand-/, '');
            const link = document.getElementById('summary-link-' + safeKey);
            if (link) link.classList.add('expanded');
            const textarea = document.getElementById('reply-text-' + expandId);
            if (textarea) {
                textarea.value = state.text;
                if (state.focused) {
                    textarea.focus();
                    if (state.selectionStart !== null && state.selectionEnd !== null) {
                        textarea.setSelectionRange(state.selectionStart, state.selectionEnd);
                    }
                }
            }
        });
        updateJiraKpis(filtered);
    }

    function updateJiraKpis(tickets) {
        const totalEl = document.getElementById('jira-kpi-total');
        const progressEl = document.getElementById('jira-kpi-progress');
        const doneEl = document.getElementById('jira-kpi-done');
        const unassignedEl = document.getElementById('jira-kpi-unassigned');
        const incidentsEl = document.getElementById('jira-kpi-incidents');
        if (!totalEl) return;
 
        totalEl.textContent = tickets.length;

        // Card: Criados Hoje
        const todayEl = document.getElementById('jira-kpi-today');
        if (todayEl) {
            const now = new Date();
            const todayCount = tickets.filter(t => {
                if (!t.created_at) return false;
                const createdDate = new Date(t.created_at);
                return createdDate.getDate() === now.getDate() &&
                       createdDate.getMonth() === now.getMonth() &&
                       createdDate.getFullYear() === now.getFullYear();
            }).length;
            todayEl.textContent = todayCount;
        }
        
        if (progressEl) {
            const inProgressCount = tickets.filter(t => {
                const s = t.status.toLowerCase();
                return s.includes('progress') || s.includes('review') || s.includes('teste');
            }).length;
            progressEl.textContent = inProgressCount;
        }
 
        if (doneEl) {
            const doneCount = tickets.filter(t => {
                const s = t.status.toLowerCase();
                return s.includes('done') || s.includes('closed') || s.includes('resolvido');
            }).length;
            doneEl.textContent = doneCount;
        }
 
        if (unassignedEl) {
            const unassignedCount = tickets.filter(t => {
                return !t.assignee || t.assignee.trim() === "" || t.assignee.toLowerCase() === "sem responsável";
            }).length;
            unassignedEl.textContent = unassignedCount;
 
            const cardEl = document.getElementById('jira-card-unassigned');
            if (cardEl) {
                if (unassignedCount > 0) {
                    cardEl.classList.add('status-red');
                } else {
                    cardEl.classList.remove('status-red');
                }
            }
        }
 
        if (incidentsEl) {
            const incidentsCount = tickets.filter(t => {
                return t.ticket_type && t.ticket_type.toLowerCase() === "incident";
            }).length;
            incidentsEl.textContent = incidentsCount;
 
            const cardEl = document.getElementById('jira-card-incidents');
            if (cardEl) {
                if (incidentsCount !== 0) {
                    cardEl.style.backgroundColor = '';
                    cardEl.style.borderColor = '';
                    cardEl.classList.add('status-red');
                } else {
                    cardEl.classList.remove('status-red');
                }
            }
        }

        // New Card: Work In Progress (WIP)
        const wipEl = document.getElementById('jira-kpi-wip');
        if (wipEl) {
            const wipCount = tickets.filter(t => {
                const s = (t.status || '').toLowerCase().trim();
                return s === 'work in progress';
            }).length;
            wipEl.textContent = wipCount;
        }

        // New Card: In Review
        const reviewEl = document.getElementById('jira-kpi-review');
        if (reviewEl) {
            const reviewCount = tickets.filter(t => {
                const s = (t.status || '').toLowerCase().trim();
                return s === 'in review';
            }).length;
            reviewEl.textContent = reviewCount;
        }

        // New Card: Waiting for Customer
        const customerEl = document.getElementById('jira-kpi-waiting-customer');
        if (customerEl) {
            const customerCount = tickets.filter(t => {
                const s = (t.status || '').toLowerCase().trim();
                return s === 'waiting for customer';
            }).length;
            customerEl.textContent = customerCount;
        }

        // New Card: Waiting for Specialized Support
        const supportEl = document.getElementById('jira-kpi-waiting-support');
        if (supportEl) {
            const supportCount = tickets.filter(t => {
                const s = (t.status || '').toLowerCase().trim();
                return s === 'waiting for specialized support';
            }).length;
            supportEl.textContent = supportCount;
        }
 
        const slaBreachedEl = document.getElementById('jira-kpi-sla-breached');
        if (slaBreachedEl) {
            const breachedCount = tickets.filter(t => {
                return t.time_to_resolution && t.time_to_resolution.toLowerCase().includes("excedido");
            }).length;
            slaBreachedEl.textContent = breachedCount;
 
            const cardEl = document.getElementById('jira-card-sla-breached');
            if (cardEl) {
                if (breachedCount > 0) {
                    cardEl.classList.add('status-red');
                } else {
                    cardEl.classList.remove('status-red');
                }
            }
        }
    }

    // Set up JIRA action listeners
    document.addEventListener('DOMContentLoaded', () => {
        const searchInput = document.getElementById('jira-search-input');
        if (searchInput) {
            searchInput.addEventListener('input', filterAndRenderJiraTickets);
        }

        const stateFilter = document.getElementById('jira-filter-state');
        if (stateFilter) {
            stateFilter.addEventListener('change', handleJiraStateFilterChange);
        }

        const jiraFilters = [
            'jira-filter-team',
            'jira-filter-stream',
            'jira-filter-ticket-type',
            'jira-filter-priority',
            'jira-filter-assignee',
            'jira-filter-creator',
            'jira-filter-process',
            'jira-filter-supplier'
        ];

        jiraFilters.forEach(id => {
            const el = document.getElementById(id);
            if (el) {
                el.addEventListener('change', () => {
                    const currentState = document.getElementById('jira-filter-state')?.value || 'open';
                    if (currentState === 'closed' && (id === 'jira-filter-team' || id === 'jira-filter-assignee')) {
                        handleJiraStateFilterChange();
                    } else {
                        filterAndRenderJiraTickets();
                    }
                });
            }
        });

        const filterKey = document.getElementById('jira-filter-key');
        if (filterKey) {
            filterKey.addEventListener('input', filterAndRenderJiraTickets);
        }

        const btnClearFilters = document.getElementById('btn-clear-jira-filters');
        if (btnClearFilters) {
            btnClearFilters.addEventListener('click', () => {
                const stateSelect = document.getElementById('jira-filter-state');
                if (stateSelect) stateSelect.value = 'open';
                jiraClosedTickets = [];

                jiraFilters.forEach(id => {
                    const el = document.getElementById(id);
                    if (el) el.value = '';
                });
                if (filterKey) filterKey.value = '';
                if (searchInput) searchInput.value = '';
                
                // Reset sorting state
                jiraSortColumn = null;
                jiraSortAscending = true;
                const columns = ['key', 'summary', 'status', 'project', 'team', 'stream', 'ticket_type', 'priority', 'time_to_resolution', 'creator', 'assignee', 'process', 'supplier'];
                columns.forEach(col => {
                    const iconEl = document.getElementById(`sort-icon-${col}`);
                    if (iconEl) {
                        iconEl.innerHTML = '↕';
                        iconEl.style.opacity = '0.5';
                        iconEl.style.color = '';
                    }
                });

                // Reset active JIRA KPI Card filter
                activeKpiCardFilter = null;
                updateKpiCardHighlight();
                
                filterAndRenderJiraTickets();
            });
        }

        const syncBtn = document.getElementById('jira-sync-btn');
        const syncIcon = document.getElementById('jira-sync-icon');
        if (syncBtn) {
            syncBtn.addEventListener('click', async () => {
                syncBtn.disabled = true;
                if (syncIcon) syncIcon.style.animation = 'spin 1.5s linear infinite';
                
                try {
                    const res = await fetch('/api/jira/sync', { method: 'POST' });
                    if (!res.ok) throw new Error('Falha ao sincronizar com o JIRA');
                    await loadJiraTickets();
                } catch (err) {
                    alert('Erro durante sincronização manual: ' + err.message);
                } finally {
                    syncBtn.disabled = false;
                    if (syncIcon) syncIcon.style.animation = '';
                }
            });
        }

        // ── Auto-sync JIRA tickets on a configurable interval ────────────
        setInterval(async () => {
            const ticketsWrapper = document.getElementById('view-jira-tickets-wrapper');
            const dashWrapper = document.getElementById('view-jira-dashboard');
            const jiraView = document.getElementById('view-jira');
            const jiraVisible =
                (ticketsWrapper && ticketsWrapper.style.display !== 'none') ||
                (dashWrapper && dashWrapper.style.display !== 'none') ||
                (jiraView && jiraView.style.display !== 'none');
            // Refresh whenever any JIRA surface is visible, pausing while an inline comment panel is open.
            if (jiraVisible) {
                if (hasOpenJiraReplyPanel()) {
                    jiraDeferredAutoRefresh = true;
                    return;
                }
                jiraDeferredAutoRefresh = false;
                await loadJiraTickets(true);
                if (dashWrapper && dashWrapper.style.display !== 'none') {
                    applyDashFilters();
                }
            }
        }, JIRA_POLL_SECONDS * 1000);
        // ─────────────────────────────────────────────────────────────────

        // Set up Dashboard filter listeners
        const dashFilterIds = [
            'dash-filter-team', 'dash-filter-stream', 'dash-filter-ticket-type',
            'dash-filter-priority', 'dash-filter-assignee', 'dash-filter-creator', 'dash-filter-process'
        ];
        dashFilterIds.forEach(id => {
            const el = document.getElementById(id);
            if (el) el.addEventListener('change', applyDashFilters);
        });
        const dashSearch = document.getElementById('dash-filter-search');
        if (dashSearch) dashSearch.addEventListener('input', applyDashFilters);
        const dashClear = document.getElementById('dash-clear-filters');
        if (dashClear) {
            dashClear.addEventListener('click', () => {
                dashFilterIds.forEach(id => { const el = document.getElementById(id); if (el) el.value = ''; });
                const s = document.getElementById('dash-filter-search'); if (s) s.value = '';
                applyDashFilters();
            });
        }

        // Set up History action listeners
        const historySearchInput = document.getElementById('history-search-input');
        if (historySearchInput) {
            historySearchInput.addEventListener('input', filterAndRenderHistoryJobs);
        }

        const historyRefreshBtn = document.getElementById('history-refresh-btn');
        const historyRefreshIcon = document.getElementById('history-refresh-icon');
        if (historyRefreshBtn) {
            historyRefreshBtn.addEventListener('click', async () => {
                historyRefreshBtn.disabled = true;
                if (historyRefreshIcon) historyRefreshIcon.style.animation = 'spin 1.5s linear infinite';
                
                try {
                    await loadHistoryJobs();
                } catch (err) {
                    alert('Erro ao atualizar histórico: ' + err.message);
                } finally {
                    historyRefreshBtn.disabled = false;
                    if (historyRefreshIcon) historyRefreshIcon.style.animation = '';
                }
            });
        }
    });

    // ─── JIRA Dashboard ────────────────────────────────────────────────────────

    function populateDashFilter(selectId, tickets, field, placeholder) {
        const sel = document.getElementById(selectId);
        if (!sel) return;
        const current = sel.value;
        
        let filteredTickets = tickets;
        if (selectId === 'dash-filter-assignee') {
            const activeTeamFilter = document.getElementById('dash-filter-team')?.value || '';
            if (activeTeamFilter) {
                filteredTickets = tickets.filter(t => (t.team || '').trim() === activeTeamFilter);
            }
        }
        
        const valuesSet = new Set(filteredTickets.map(t => (t[field] || '').trim()).filter(v => v && String(v).trim() !== ""));
        
        if (selectId === 'dash-filter-assignee') {
            const activeTeamFilter = document.getElementById('dash-filter-team')?.value || '';
            if (activeTeamFilter && TEAM_MEMBERS[activeTeamFilter]) {
                TEAM_MEMBERS[activeTeamFilter].forEach(member => valuesSet.add(member));
            }
        }
        
        const values = Array.from(valuesSet).sort((a, b) => a.localeCompare(b));
        sel.innerHTML = `<option value="">${placeholder}</option>` +
            values.map(v => `<option value="${escapeHtml(v)}"${v === current ? ' selected' : ''}>${escapeHtml(v)}</option>`).join('');
    }

    function applyDashFilters() {
        const val = id => (document.getElementById(id)?.value || '').trim();
        const query = (document.getElementById('dash-filter-search')?.value || '').toLowerCase().trim();

        const filtered = jiraTickets.filter(t => {
            if (val('dash-filter-team') && (t.team || '').trim() !== val('dash-filter-team')) return false;
            if (val('dash-filter-stream') && (t.stream || '').trim() !== val('dash-filter-stream')) return false;
            if (val('dash-filter-ticket-type') && (t.ticket_type || '').trim() !== val('dash-filter-ticket-type')) return false;
            if (val('dash-filter-priority') && (t.priority || '').trim() !== val('dash-filter-priority')) return false;
            if (val('dash-filter-assignee') && (t.assignee || '').trim() !== val('dash-filter-assignee')) return false;
            if (val('dash-filter-creator') && (t.creator || '').trim() !== val('dash-filter-creator')) return false;
            if (val('dash-filter-process') && (t.process || '').trim() !== val('dash-filter-process')) return false;
            if (query && !((t.summary || '') + (t.key || '')).toLowerCase().includes(query)) return false;
            return true;
        });

        // Update count badge
        const countEl = document.getElementById('dash-filter-count');
        if (countEl) {
            const active = ['dash-filter-team','dash-filter-stream','dash-filter-ticket-type',
                'dash-filter-priority','dash-filter-assignee','dash-filter-creator','dash-filter-process']
                .filter(id => val(id)).length + (query ? 1 : 0);
            countEl.textContent = active > 0
                ? `${filtered.length} de ${jiraTickets.length} tickets`
                : `${jiraTickets.length} tickets`;
            countEl.style.color = active > 0 ? 'var(--primary)' : 'var(--text-secondary)';
        }

        renderJiraDashboard(filtered);
    }

    function renderJiraDashboard(tickets) {
        if (!tickets) tickets = jiraTickets;

        // ── Populate filter dropdowns from full data first ──
        populateDashFilter('dash-filter-team', jiraTickets, 'team', 'Todas as equipas');
        populateDashFilter('dash-filter-stream', jiraTickets, 'stream', 'Todos os streams');
        populateDashFilter('dash-filter-ticket-type', jiraTickets, 'ticket_type', 'Todos os tipos');
        populateDashFilter('dash-filter-priority', jiraTickets, 'priority', 'Todas as prioridades');
        populateDashFilter('dash-filter-assignee', jiraTickets, 'assignee', 'Todos os responsáveis');
        populateDashFilter('dash-filter-creator', jiraTickets, 'creator', 'Todos os criadores');
        populateDashFilter('dash-filter-process', jiraTickets, 'process', 'Todos os processos');

        // Update count on first render
        const dashCountEl = document.getElementById('dash-filter-count');
        if (dashCountEl && !dashCountEl.textContent) dashCountEl.textContent = `${tickets.length} tickets`;

        // ── helpers ──
        function count(arr, key, val) {
            return arr.filter(t => (t[key] || '').trim() === val).length;
        }
        function countByField(arr, field) {
            const map = {};
            arr.forEach(t => {
                const v = (t[field] || 'Desconhecido').trim();
                map[v] = (map[v] || 0) + 1;
            });
            return map;
        }
        function sortedEntries(map, limit) {
            return Object.entries(map).sort((a,b) => b[1]-a[1]).slice(0, limit || 999);
        }
        const isDark = document.documentElement.classList.contains('dark') ||
                       document.body.dataset.theme === 'dark' ||
                       getComputedStyle(document.documentElement).getPropertyValue('--bg-main').includes('1');
        const textColor = getComputedStyle(document.documentElement).getPropertyValue('--text-secondary').trim() || '#9ca3af';

        // ── PALETTE ──
        const PALETTE = [
            '#6366f1','#3b82f6','#10b981','#f59e0b','#ef4444',
            '#8b5cf6','#ec4899','#14b8a6','#f97316','#06b6d4'
        ];

        // ── DONUT CHART ──
        function drawDonut(canvasId, data, legendId, centerTotalId) {
            const canvas = document.getElementById(canvasId);
            if (!canvas) return;
            const ctx = canvas.getContext('2d');
            const W = canvas.width, H = canvas.height;
            ctx.clearRect(0, 0, W, H);
            const total = data.reduce((s, d) => s + d.value, 0);
            if (centerTotalId) {
                const el = document.getElementById(centerTotalId);
                if (el) el.textContent = total;
            }
            if (total === 0) {
                ctx.beginPath();
                ctx.arc(W/2, H/2, H/2 - 10, 0, Math.PI*2);
                ctx.strokeStyle = '#374151';
                ctx.lineWidth = 22;
                ctx.stroke();
                return;
            }
            let angle = -Math.PI / 2;
            const r = H/2 - 10;
            const inner = r * 0.58;
            data.forEach((d, i) => {
                const slice = (d.value / total) * Math.PI * 2;
                ctx.beginPath();
                ctx.moveTo(W/2, H/2);
                ctx.arc(W/2, H/2, r, angle, angle + slice);
                ctx.closePath();
                ctx.fillStyle = d.color;
                ctx.fill();
                angle += slice;
            });
            // Inner circle
            ctx.beginPath();
            ctx.arc(W/2, H/2, inner, 0, Math.PI*2);
            ctx.fillStyle = getComputedStyle(document.documentElement).getPropertyValue('--card-bg') || '#1a1f2e';
            ctx.fill();
            // Legend
            if (legendId) {
                const leg = document.getElementById(legendId);
                if (leg) {
                    leg.innerHTML = data.map(d => `
                        <div style="display:flex;align-items:center;gap:7px;justify-content:space-between;">
                          <div style="display:flex;align-items:center;gap:6px;">
                            <span style="width:9px;height:9px;border-radius:50%;background:${d.color};flex-shrink:0;"></span>
                            <span style="color:var(--text-primary);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:130px;">${escapeHtml(d.label)}</span>
                          </div>
                          <span style="font-weight:700;color:var(--text-primary);">${d.value}</span>
                        </div>`).join('');
                }
            }
        }

        // ── BAR CHART ──
        function drawBar(canvasId, labels, values, colors) {
            const canvas = document.getElementById(canvasId);
            if (!canvas) return;
            // Set canvas pixel size from layout size
            const parent = canvas.parentElement;
            canvas.width = parent ? parent.clientWidth || 260 : 260;
            canvas.height = 180;
            const ctx = canvas.getContext('2d');
            const W = canvas.width, H = canvas.height;
            ctx.clearRect(0, 0, W, H);
            const max = Math.max(...values, 1);
            const pad = { top: 10, right: 10, bottom: 38, left: 28 };
            const chartW = W - pad.left - pad.right;
            const chartH = H - pad.top - pad.bottom;
            const barW = Math.max(4, (chartW / labels.length) - 6);

            // Grid lines
            ctx.strokeStyle = 'rgba(255,255,255,0.06)';
            ctx.lineWidth = 1;
            [0.25, 0.5, 0.75, 1].forEach(f => {
                const y = pad.top + chartH * (1 - f);
                ctx.beginPath(); ctx.moveTo(pad.left, y); ctx.lineTo(W - pad.right, y); ctx.stroke();
                ctx.fillStyle = textColor;
                ctx.font = '9px Inter,system-ui,sans-serif';
                ctx.textAlign = 'right';
                ctx.fillText(Math.round(max * f), pad.left - 4, y + 3);
            });

            labels.forEach((lbl, i) => {
                const x = pad.left + i * (chartW / labels.length) + (chartW / labels.length - barW) / 2;
                const barH = (values[i] / max) * chartH;
                const y = pad.top + chartH - barH;
                // Bar
                const grad = ctx.createLinearGradient(x, y, x, y + barH);
                const col = colors[i % colors.length];
                grad.addColorStop(0, col);
                grad.addColorStop(1, col + '55');
                ctx.fillStyle = grad;
                const radius = Math.min(5, barW / 2);
                ctx.beginPath();
                ctx.moveTo(x + radius, y);
                ctx.lineTo(x + barW - radius, y);
                ctx.quadraticCurveTo(x + barW, y, x + barW, y + radius);
                ctx.lineTo(x + barW, y + barH);
                ctx.lineTo(x, y + barH);
                ctx.lineTo(x, y + radius);
                ctx.quadraticCurveTo(x, y, x + radius, y);
                ctx.closePath();
                ctx.fill();
                // Value on top
                ctx.fillStyle = textColor;
                ctx.font = 'bold 10px Inter,system-ui,sans-serif';
                ctx.textAlign = 'center';
                if (values[i] > 0) ctx.fillText(values[i], x + barW / 2, y - 3);
                // Label
                ctx.fillStyle = textColor;
                ctx.font = '9px Inter,system-ui,sans-serif';
                ctx.textAlign = 'center';
                const truncLbl = lbl.length > 8 ? lbl.slice(0, 7) + '…' : lbl;
                ctx.fillText(truncLbl, x + barW / 2, H - pad.bottom + 14);
            });
        }

        // ── HORIZONTAL BAR CHART ──
        function drawHorizontalBar(canvasId, labels, values, colors) {
            const canvas = document.getElementById(canvasId);
            if (!canvas) return;
            const parent = canvas.parentElement;
            canvas.width = parent ? parent.clientWidth || 260 : 260;
            canvas.height = 180;
            const ctx = canvas.getContext('2d');
            const W = canvas.width, H = canvas.height;
            ctx.clearRect(0, 0, W, H);

            const max = Math.max(...values, 1);
            const pad = { top: 15, right: 30, bottom: 10, left: 40 };
            const chartW = W - pad.left - pad.right;
            const chartH = H - pad.top - pad.bottom;
            const barH = Math.max(4, (chartH / labels.length) - 8);

            // Vertical grid lines
            ctx.strokeStyle = 'rgba(255,255,255,0.06)';
            ctx.lineWidth = 1;
            [0.25, 0.5, 0.75, 1].forEach(f => {
                const x = pad.left + chartW * f;
                ctx.beginPath(); ctx.moveTo(x, pad.top); ctx.lineTo(x, H - pad.bottom); ctx.stroke();
            });

            labels.forEach((lbl, i) => {
                const y = pad.top + i * (chartH / labels.length) + (chartH / labels.length - barH) / 2;
                const barW = (values[i] / max) * chartW;
                const x = pad.left;

                // Gradient
                const grad = ctx.createLinearGradient(x, y, x + barW, y);
                const col = colors[i % colors.length];
                grad.addColorStop(0, col + '55');
                grad.addColorStop(1, col);
                ctx.fillStyle = grad;

                // Rounded bar
                const radius = Math.min(5, barH / 2);
                ctx.beginPath();
                ctx.moveTo(x, y);
                ctx.lineTo(x + barW - radius, y);
                ctx.quadraticCurveTo(x + barW, y, x + barW, y + radius);
                ctx.lineTo(x + barW, y + barH - radius);
                ctx.quadraticCurveTo(x + barW, y + barH, x + barW - radius, y + barH);
                ctx.lineTo(x, y + barH);
                ctx.closePath();
                ctx.fill();

                // Value next to the bar
                ctx.fillStyle = textColor;
                ctx.font = 'bold 10px Inter,system-ui,sans-serif';
                ctx.textAlign = 'left';
                if (values[i] > 0) {
                    ctx.fillText(values[i], x + barW + 5, y + barH / 2 + 3);
                }

                // Label on the left
                ctx.fillStyle = textColor;
                ctx.font = '9px Inter,system-ui,sans-serif';
                ctx.textAlign = 'right';
                ctx.fillText(lbl, x - 6, y + barH / 2 + 3);
            });
        }


        // ─── 1. Status list (Somente tickets em aberto, igual imagem JIRA Live)
        const openTicketsForStatus = tickets.filter(t => {
            const s = (t.status || '').toLowerCase().trim();
            return !['done', 'closed', 'concluído', 'resolvido', 'fechado', 'fechada', 'cancelled'].includes(s);
        });

        const countStatus = (statusNameList) => {
            return openTicketsForStatus.filter(t => {
                const s = (t.status || '').toLowerCase().trim();
                return statusNameList.includes(s);
            }).length;
        };

        const inReviewCount = countStatus(['in review', 'sob revisão']);
        const wipCount = countStatus(['work in progress', 'em progresso', 'wip']);
        const reopenedCount = countStatus(['reopened', 'reaberto']);
        const waitingSupportCount = countStatus(['waiting for specialized support', 'aguarda suporte especializado', 'waiting for specialized support']);
        const waitingCustomerCount = countStatus(['waiting for customer', 'aguarda cliente']);
        const totalOpen = inReviewCount + wipCount + reopenedCount + waitingSupportCount + waitingCustomerCount;

        // Update UI elements
        const totalEl = document.getElementById('status-val-total');
        if (totalEl) totalEl.textContent = totalOpen;

        const inReviewEl = document.getElementById('status-val-in-review');
        if (inReviewEl) inReviewEl.textContent = inReviewCount;

        const wipEl = document.getElementById('status-val-wip');
        if (wipEl) wipEl.textContent = wipCount;

        const reopenedEl = document.getElementById('status-val-reopened');
        if (reopenedEl) reopenedEl.textContent = reopenedCount;

        const supportEl = document.getElementById('status-val-waiting-support');
        if (supportEl) supportEl.textContent = waitingSupportCount;

        const customerEl = document.getElementById('status-val-waiting-customer');
        if (customerEl) customerEl.textContent = waitingCustomerCount;

        // Update last refreshed time
        const refreshEl = document.getElementById('status-card-refresh-time');
        if (refreshEl) {
            const now = new Date();
            const pad = n => String(n).padStart(2, '0');
            refreshEl.textContent = `Last refreshed at ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`;
        }

        // ─── 1.5. User Status Table (Distribuição por Utilizador / Status) ───
        const userStatusGroups = {};
        openTicketsForStatus.forEach(t => {
            let assignee = (t.assignee || '').trim();
            if (!assignee || assignee.toLowerCase() === 'sem responsável') {
                assignee = 'Sem responsável';
            }
            if (!userStatusGroups[assignee]) {
                userStatusGroups[assignee] = {
                    rev: 0,
                    wip: 0,
                    reo: 0,
                    sup: 0,
                    cli: 0,
                    total: 0
                };
            }
            const s = (t.status || '').toLowerCase().trim();
            if (['in review', 'sob revisão'].includes(s)) {
                userStatusGroups[assignee].rev++;
            } else if (['work in progress', 'em progresso', 'wip'].includes(s)) {
                userStatusGroups[assignee].wip++;
            } else if (['reopened', 'reaberto'].includes(s)) {
                userStatusGroups[assignee].reo++;
            } else if (['waiting for specialized support', 'aguarda suporte especializado'].includes(s)) {
                userStatusGroups[assignee].sup++;
            } else if (['waiting for customer', 'aguarda cliente'].includes(s)) {
                userStatusGroups[assignee].cli++;
            }
            userStatusGroups[assignee].total++;
        });

        const sortedStatusAssignees = Object.keys(userStatusGroups).sort((a, b) => {
            if (a === 'Sem responsável') return 1;
            if (b === 'Sem responsável') return -1;
            return a.localeCompare(b);
        });

        let totalRev = 0, totalWip = 0, totalReo = 0, totalSup = 0, totalCli = 0, grandStatusTotal = 0;

        sortedStatusAssignees.forEach(assignee => {
            const data = userStatusGroups[assignee];
            totalRev += data.rev;
            totalWip += data.wip;
            totalReo += data.reo;
            totalSup += data.sup;
            totalCli += data.cli;
            grandStatusTotal += data.total;
        });

        const statusTbodyEl = document.getElementById('user-status-table-body');
        if (statusTbodyEl) {
            if (sortedStatusAssignees.length === 0) {
                statusTbodyEl.innerHTML = `<tr><td colspan="7" style="padding: 16px; text-align: center; color: var(--text-secondary);">Sem dados de pendências por utilizador.</td></tr>`;
            } else {
                statusTbodyEl.innerHTML = sortedStatusAssignees.map(assignee => {
                    const data = userStatusGroups[assignee];
                    return `
                        <tr style="border-bottom: 1px solid var(--border-color); height: 38px;">
                          <td style="text-align: left; padding: 10px 14px; font-weight: 500; color: var(--text-primary); white-space: nowrap;">${escapeHtml(assignee)}</td>
                          <td style="text-align: center; padding: 10px 14px; font-weight: 600; color: ${data.rev > 0 ? 'var(--text-primary)' : 'var(--text-secondary)'};">${data.rev}</td>
                          <td style="text-align: center; padding: 10px 14px; font-weight: 600; color: ${data.wip > 0 ? 'var(--text-primary)' : 'var(--text-secondary)'};">${data.wip}</td>
                          <td style="text-align: center; padding: 10px 14px; font-weight: 600; color: ${data.reo > 0 ? 'var(--text-primary)' : 'var(--text-secondary)'};">${data.reo}</td>
                          <td style="text-align: center; padding: 10px 14px; font-weight: 600; color: ${data.sup > 0 ? 'var(--text-primary)' : 'var(--text-secondary)'};">${data.sup}</td>
                          <td style="text-align: center; padding: 10px 14px; font-weight: 600; color: ${data.cli > 0 ? 'var(--text-primary)' : 'var(--text-secondary)'};">${data.cli}</td>
                          <td style="text-align: center; padding: 10px 14px; font-weight: 800; color: var(--text-primary);">${data.total}</td>
                        </tr>
                    `;
                }).join('');
            }
        }

        const footerRev = document.getElementById('user-status-total-rev');
        if (footerRev) footerRev.textContent = totalRev;
        const footerWip = document.getElementById('user-status-total-wip');
        if (footerWip) footerWip.textContent = totalWip;
        const footerReo = document.getElementById('user-status-total-reo');
        if (footerReo) footerReo.textContent = totalReo;
        const footerSup = document.getElementById('user-status-total-sup');
        if (footerSup) footerSup.textContent = totalSup;
        const footerCli = document.getElementById('user-status-total-cli');
        if (footerCli) footerCli.textContent = totalCli;
        const footerGrand = document.getElementById('user-status-total-grand');
        if (footerGrand) footerGrand.textContent = grandStatusTotal;

        const countStatsEl = document.getElementById('user-status-count-stats');
        if (countStatsEl) {
            countStatsEl.textContent = `Mostrando ${sortedStatusAssignees.length} de ${sortedStatusAssignees.length} estatísticas.`;
        }

        const userRefreshEl = document.getElementById('user-status-refresh-time');
        if (userRefreshEl) {
            const now = new Date();
            const pad = n => String(n).padStart(2, '0');
            userRefreshEl.textContent = `Last refreshed at ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`;
        }


        // ─── 1.6. User Ticket Type Table (Distribuição por Utilizador / Tipo de Ticket) ───
        const userTypeGroups = {};
        openTicketsForStatus.forEach(t => {
            let assignee = (t.assignee || '').trim();
            if (!assignee || assignee.toLowerCase() === 'sem responsável') {
                assignee = 'Sem responsável';
            }
            if (!userTypeGroups[assignee]) {
                userTypeGroups[assignee] = {
                    sr: 0,
                    inc: 0,
                    prj: 0,
                    total: 0
                };
            }
            const type = (t.ticket_type || '').toLowerCase().trim();
            if (type.includes('incident')) {
                userTypeGroups[assignee].inc++;
            } else if (type.includes('request') || type.includes('service')) {
                userTypeGroups[assignee].sr++;
            } else {
                userTypeGroups[assignee].prj++;
            }
            userTypeGroups[assignee].total++;
        });

        const sortedTypeAssignees = Object.keys(userTypeGroups).sort((a, b) => {
            if (a === 'Sem responsável') return 1;
            if (b === 'Sem responsável') return -1;
            return a.localeCompare(b);
        });

        let totalTypeSr = 0, totalTypeInc = 0, totalTypePrj = 0, grandTypeTotal = 0;

        sortedTypeAssignees.forEach(assignee => {
            const data = userTypeGroups[assignee];
            totalTypeSr += data.sr;
            totalTypeInc += data.inc;
            totalTypePrj += data.prj;
            grandTypeTotal += data.total;
        });

        const typeTbodyEl = document.getElementById('user-type-table-body');
        if (typeTbodyEl) {
            if (sortedTypeAssignees.length === 0) {
                typeTbodyEl.innerHTML = `<tr><td colspan="5" style="padding: 16px; text-align: center; color: var(--text-secondary);">Sem dados de pendências por utilizador.</td></tr>`;
            } else {
                typeTbodyEl.innerHTML = sortedTypeAssignees.map(assignee => {
                    const data = userTypeGroups[assignee];
                    return `
                        <tr style="border-bottom: 1px solid var(--border-color); height: 38px;">
                          <td style="text-align: left; padding: 10px 14px; font-weight: 500; color: var(--text-primary); white-space: nowrap;">${escapeHtml(assignee)}</td>
                          <td style="text-align: center; padding: 10px 14px; font-weight: 600; color: ${data.sr > 0 ? 'var(--text-primary)' : 'var(--text-secondary)'};">${data.sr}</td>
                          <td style="text-align: center; padding: 10px 14px; font-weight: 600; color: ${data.inc > 0 ? 'var(--text-primary)' : 'var(--text-secondary)'};">${data.inc}</td>
                          <td style="text-align: center; padding: 10px 14px; font-weight: 600; color: ${data.prj > 0 ? 'var(--text-primary)' : 'var(--text-secondary)'};">${data.prj}</td>
                          <td style="text-align: center; padding: 10px 14px; font-weight: 800; color: var(--text-primary);">${data.total}</td>
                        </tr>
                    `;
                }).join('');
            }
        }

        const footerSr = document.getElementById('user-type-total-sr');
        if (footerSr) footerSr.textContent = totalTypeSr;
        const footerInc = document.getElementById('user-type-total-inc');
        if (footerInc) footerInc.textContent = totalTypeInc;
        const footerPrj = document.getElementById('user-type-total-prj');
        if (footerPrj) footerPrj.textContent = totalTypePrj;
        const footerTypeGrand = document.getElementById('user-type-total-grand');
        if (footerTypeGrand) footerTypeGrand.textContent = grandTypeTotal;

        const countTypeStatsEl = document.getElementById('user-type-count-stats');
        if (countTypeStatsEl) {
            countTypeStatsEl.textContent = `Mostrando ${sortedTypeAssignees.length} de ${sortedTypeAssignees.length} estatísticas.`;
        }

        const typeRefreshEl = document.getElementById('user-type-refresh-time');
        if (typeRefreshEl) {
            const now = new Date();
            const pad = n => String(n).padStart(2, '0');
            typeRefreshEl.textContent = `Last refreshed at ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`;
        }


        // ─── 2. Priority bar ───
        const PRIORITY_ORDER = ['Critical','Highest','High','Medium','Low','Lowest'];
        const prioMap = countByField(openTicketsForStatus, 'priority');
        const prioColors = { Critical:'#ef4444', Highest:'#f97316', High:'#f59e0b', Medium:'#3b82f6', Low:'#10b981', Lowest:'#6366f1' };
        const prioLabels = PRIORITY_ORDER.filter(p => prioMap[p] > 0);
        const prioValues = prioLabels.map(p => prioMap[p]);
        const prioColArr = prioLabels.map(p => prioColors[p] || '#6366f1');
        // Also include unknown priorities
        Object.keys(prioMap).forEach(p => { if (!PRIORITY_ORDER.includes(p)) { prioLabels.push(p); prioValues.push(prioMap[p]); prioColArr.push('#8b5cf6'); } });
        drawBar('dash-chart-priority', prioLabels.length ? prioLabels : ['Sem dados'], prioValues.length ? prioValues : [0], prioColArr.length ? prioColArr : ['#6366f1']);

        // ─── 4. Process Table (Replacing Team bar) ───
        const processMap = {};
        let totalProcessTickets = 0;
        const currentYear = new Date().getFullYear();
        tickets.forEach(t => {
            const s = (t.status || '').toLowerCase().trim();
            const isOpen = !['done', 'closed', 'concluído', 'resolvido', 'fechado', 'fechada', 'cancelled'].includes(s);
            let isCurrentYear = isOpen;
            if (!isOpen && t.resolved_at) {
                const resDate = new Date(t.resolved_at);
                if (!isNaN(resDate.getTime()) && resDate.getFullYear() === currentYear) {
                    isCurrentYear = true;
                }
            }
            if (!isCurrentYear) return;

            const p = (t.process && t.process.trim()) ? t.process.trim() : 'Sem processo';
            processMap[p] = (processMap[p] || 0) + 1;
            totalProcessTickets++;
        });

        const sortedProcesses = Object.entries(processMap)
            .sort((a, b) => b[1] - a[1]);

        const processTbodyEl = document.getElementById('user-process-table-body');
        if (processTbodyEl) {
            if (sortedProcesses.length === 0) {
                processTbodyEl.innerHTML = `<tr><td colspan="3" style="padding: 16px; text-align: center; color: var(--text-secondary);">Sem dados de processos.</td></tr>`;
            } else {
                processTbodyEl.innerHTML = sortedProcesses.map(([proc, count]) => {
                    const pct = totalProcessTickets > 0 ? ((count / totalProcessTickets) * 100).toFixed(1) : '0.0';
                    return `
                        <tr style="border-bottom: 1px solid var(--border-color); height: 32px;">
                          <td style="text-align: left; padding: 6px 8px; font-weight: 500; color: var(--text-primary); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 140px;" title="${escapeHtml(proc)}">${escapeHtml(proc)}</td>
                          <td style="text-align: center; padding: 6px 8px; font-weight: 700; color: var(--text-primary);">${count}</td>
                          <td style="text-align: center; padding: 6px 8px; font-weight: 600; color: var(--text-secondary);">${pct}%</td>
                        </tr>
                    `;
                }).join('');
            }
        }

        // ─── 5. Tickets por Ano bar chart (Replacing SLA donut) ───
        const yearMap = {
            2023: 12815,
            2024: 7929,
            2025: 5691
        };
        tickets.forEach(t => {
            if (!t.resolved_at) return;
            const resDate = new Date(t.resolved_at);
            if (isNaN(resDate.getTime())) return;
            const year = resDate.getFullYear();
            if (year >= 2026) {
                yearMap[year] = (yearMap[year] || 0) + 1;
            }
        });

        const sortedYears = Object.keys(yearMap).sort((a, b) => parseInt(a) - parseInt(b));
        const yearLabels = sortedYears;
        const yearValues = sortedYears.map(y => yearMap[y]);

        drawHorizontalBar('dash-chart-sla', yearLabels.length ? yearLabels : ['Sem dados'], yearValues.length ? yearValues : [0], ['#10b981']);

        // ─── 6. Top assignees bar ───
        const assigneeMap = {};
        openTicketsForStatus.forEach(t => {
            const a = (t.assignee && t.assignee.trim() && t.assignee.toLowerCase() !== 'sem responsável') ? t.assignee.trim() : null;
            if (a) assigneeMap[a] = (assigneeMap[a] || 0) + 1;
        });
        const assigneeEntries = sortedEntries(assigneeMap, 8);
        drawBar('dash-chart-assignee', assigneeEntries.map(e=>e[0]), assigneeEntries.map(e=>e[1]), PALETTE);
 
        // ─── 6.5. Time to Resolution (TTR) ───
        const EXCLUDED_TTR_TICKETS = new Set(['IZ-52956']);
        const ttrSums = Array(12).fill(0);
        const ttrCounts = Array(12).fill(0);
        let averageSum = 0;
        let averageCount = 0;
        let overallCount = 0;
        let slaOkCount = 0;
        let slaBreachedCount = 0;

        tickets.forEach(t => {
            if (t.key && EXCLUDED_TTR_TICKETS.has(t.key)) return;
            if (!t.created_at || !t.resolved_at) return;
            const createdDate = new Date(t.created_at);
            const resolvedDate = new Date(t.resolved_at);
            if (isNaN(createdDate.getTime()) || isNaN(resolvedDate.getTime())) return;

            if (resolvedDate.getFullYear() === currentYear) {
                const isProject = t.ticket_type && t.ticket_type.trim().toLowerCase() === 'project';
                
                overallCount++;

                if (isProject) {
                    slaOkCount++;
                } else {
                    if (t.time_to_resolution) {
                        const slaLower = t.time_to_resolution.toLowerCase();
                        if (slaLower.includes('atraso') || slaLower.includes('excedido')) {
                            slaBreachedCount++;
                        } else if (slaLower.includes('resolvido')) {
                            slaOkCount++;
                        }
                    }
                }

                if (!isProject) {
                    const ttrMs = resolvedDate - createdDate;
                    const ttrDays = Math.max(0, ttrMs / (1000 * 60 * 60 * 24)); // ttr in days

                    const month = resolvedDate.getMonth(); // 0-11
                    ttrSums[month] += ttrDays;
                    ttrCounts[month]++;

                    averageSum += ttrDays;
                    averageCount++;
                }
            }
        });

        const MONTH_LABELS = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];
        const ttrAverages = MONTH_LABELS.map((_, i) => {
            return ttrCounts[i] > 0 ? parseFloat((ttrSums[i] / ttrCounts[i]).toFixed(1)) : 0;
        });

        // Draw Monthly TTR Bar Chart
        drawBar('dash-chart-ttr', MONTH_LABELS, ttrAverages, ['#3b82f6']);

        // Update TTR Statistics Labels
        const avgEl = document.getElementById('ttr-val-average');
        if (avgEl) {
            avgEl.textContent = averageCount > 0 ? `${(averageSum / averageCount).toFixed(1)} dias` : '—';
        }
        const countEl = document.getElementById('ttr-val-resolved-count');
        if (countEl) {
            countEl.textContent = overallCount;
        }

        // SLA percentages
        const totalSlaResolved = slaOkCount + slaBreachedCount;
        const slaOkPercent = totalSlaResolved > 0 ? ((slaOkCount / totalSlaResolved) * 100).toFixed(1) : '0.0';
        const slaBreachedPercent = totalSlaResolved > 0 ? ((slaBreachedCount / totalSlaResolved) * 100).toFixed(1) : '0.0';

        const slaOkEl = document.getElementById('ttr-val-sla-ok');
        if (slaOkEl) {
            slaOkEl.textContent = `${slaOkPercent}% (${slaOkCount})`;
        }
        const slaBreachedEl = document.getElementById('ttr-val-sla-breached');
        if (slaBreachedEl) {
            slaBreachedEl.textContent = `${slaBreachedPercent}% (${slaBreachedCount})`;
        }

        // ─── 7. Backlog crítico ───
        const critical = tickets.filter(t => {
            const slaEx = t.time_to_resolution && t.time_to_resolution.toLowerCase().includes('excedido');
            const noAssignee = !t.assignee || t.assignee.trim() === '' || t.assignee.toLowerCase() === 'sem responsável';
            return slaEx || noAssignee;
        }).slice(0, 20);

        const backlogCountEl = document.getElementById('dash-backlog-count');
        if (backlogCountEl) backlogCountEl.textContent = critical.length + ' ticket' + (critical.length !== 1 ? 's' : '');

        const tbody = document.getElementById('dash-backlog-body');
        if (tbody) {
            if (critical.length === 0) {
                tbody.innerHTML = `<tr><td colspan="6" style="padding:20px;text-align:center;color:var(--text-secondary);">Sem tickets críticos ✅</td></tr>`;
            } else {
                const PRIORITY_COLORS = { Critical:'#ef4444', Highest:'#f97316', High:'#f59e0b', Medium:'#3b82f6', Low:'#10b981', Lowest:'#6366f1' };
                tbody.innerHTML = critical.map(t => {
                    const slaEx = t.time_to_resolution && t.time_to_resolution.toLowerCase().includes('excedido');
                    const noAssignee = !t.assignee || t.assignee.trim() === '' || t.assignee.toLowerCase() === 'sem responsável';
                    const prioColor = PRIORITY_COLORS[t.priority] || '#9ca3af';
                    const rowBg = slaEx ? 'background: rgba(239,68,68,0.04);' : 'background: rgba(245,158,11,0.04);';
                    return `<tr style="border-bottom: 1px solid var(--border-color); ${rowBg}">
                        <td style="padding:10px 12px;font-family:monospace;font-weight:bold;color:var(--primary);white-space:nowrap;">${escapeHtml(t.key || '-')}</td>
                        <td style="padding:10px 12px;color:var(--text-primary);max-width:260px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;" title="${escapeHtml(t.summary || '')}">${escapeHtml(t.summary || '-')}</td>
                        <td style="padding:10px 12px;"><span style="font-size:11px;padding:3px 8px;border-radius:5px;background:rgba(99,102,241,0.12);color:#6366f1;font-weight:600;">${escapeHtml(t.status || '-')}</span></td>
                        <td style="padding:10px 12px;"><span style="font-weight:700;color:${prioColor};">${escapeHtml(t.priority || '-')}</span></td>
                        <td style="padding:10px 12px;color:${noAssignee ? '#f59e0b' : 'var(--text-secondary)'};font-weight:${noAssignee ? '600' : '400'}">${noAssignee ? '⚠️ Sem responsável' : escapeHtml(t.assignee)}</td>
                        <td style="padding:10px 12px;"><span style="font-size:11px;padding:3px 8px;border-radius:5px;font-weight:600;${slaEx ? 'background:rgba(239,68,68,0.12);color:#ef4444;' : 'color:var(--text-secondary);'}">${escapeHtml(t.time_to_resolution || '-')}</span></td>
                    </tr>`;
                }).join('');
            }
        }
    }

    // ═══════════════════════════════════════════════════════════════
    //  DEFINIÇÕES – CRUD de Regras de Contexto do Agente SAP
    // ═══════════════════════════════════════════════════════════════

    const DEF_CAMPOS = [
        'IT SALSA - Categoria SAP',
        'Tipo de Ticket',
        'Stream',
    ];

    const DEF_CAMPO_LABELS = {
        'IT SALSA - Categoria SAP': { icon: '🏷️', color: '#6366f1', bg: 'rgba(99,102,241,0.1)' },
        'Tipo de Ticket':           { icon: '📋', color: '#f59e0b', bg: 'rgba(245,158,11,0.1)' },
        'Stream':                   { icon: '🔀', color: '#3b82f6', bg: 'rgba(59,130,246,0.1)'  },
    };

    let defEditingRuleId = null;

    async function defLoadRules() {
        const tbody = document.getElementById('def-rules-tbody');
        if (!tbody) return;
        tbody.innerHTML = `<tr><td colspan="9" style="text-align:center; padding:32px; color:#94a3b8; font-size:0.8rem;">A carregar regras...</td></tr>`;
        try {
            const res = await fetch('/api/agent/rules', { cache: 'no-store' });
            if (!res.ok) throw new Error('Falha ao carregar regras');
            const data = await res.json();
            defRenderRules(data.rules || []);
        } catch (e) {
            tbody.innerHTML = `<tr><td colspan="9" style="text-align:center; padding:32px; color:#ef4444; font-size:0.8rem;">&#x26A0; Erro ao carregar regras: ${e.message}</td></tr>`;
        }
    }

    function defRenderRules(rules) {
        const tbody = document.getElementById('def-rules-tbody');
        if (!tbody) return;
        if (rules.length === 0) {
            tbody.innerHTML = `
                <tr>
                  <td colspan="9" style="text-align:center; padding:48px 24px;">
                    <div style="font-size:2rem; margin-bottom:12px;">📭</div>
                    <div style="font-size:0.85rem; font-weight:700; color:#475569; margin-bottom:6px;">Sem regras configuradas</div>
                    <div style="font-size:0.75rem; color:#94a3b8;">Clique em <strong>Nova Regra</strong> para adicionar a primeira regra de contexto.</div>
                  </td>
                </tr>`;
            return;
        }

        tbody.innerHTML = rules.map(rule => {
            const cl = DEF_CAMPO_LABELS[rule.campo] || { icon: '📌', color: '#64748b', bg: 'rgba(100,116,139,0.1)' };
            const tagsHtml = rule.tags
                ? rule.tags.split(',').map(t => t.trim()).filter(Boolean)
                    .map(t => `<span style="display:inline-block; font-size:0.62rem; font-weight:700; padding:1px 7px; border-radius:20px; background:rgba(245,158,11,0.1); color:#d97706; border:1px solid rgba(245,158,11,0.2); margin:1px 2px;">${escapeHtml(t)}</span>`)
                    .join('')
                : '<span style="color:#94a3b8; font-size:0.72rem;">—</span>';
            const transHtml = rule.transacao_sap
                ? `<span style="display:inline-flex; align-items:center; gap:4px; font-size:0.78rem; font-weight:800; padding:3px 10px; border-radius:8px; background:rgba(16,185,129,0.1); color:#059669; border:1px solid rgba(16,185,129,0.2); font-family:monospace; letter-spacing:0.05em;">&#x1F527; ${escapeHtml(rule.transacao_sap)}</span>`
                : '<span style="color:#94a3b8; font-size:0.72rem;">—</span>';
            const notasHtml = rule.notas
                ? `<span style="font-size:0.73rem; color:#475569; display:-webkit-box; -webkit-line-clamp:2; -webkit-box-orient:vertical; overflow:hidden;" title="${escapeHtml(rule.notas)}">${escapeHtml(rule.notas)}</span>`
                : '<span style="color:#94a3b8; font-size:0.72rem;">—</span>';

            return `<tr class="def-rule-row" data-id="${rule.id}" data-valor="${escapeHtml(rule.valor || '')}">
              <td style="font-size:0.8rem; max-width:180px; color:#475569;">${rule.nome_parametro ? escapeHtml(rule.nome_parametro) : '<span style="color:#94a3b8; font-size:0.72rem;">—</span>'}</td>
              <td>
                <span style="display:inline-flex; align-items:center; gap:5px; font-size:0.72rem; font-weight:700; padding:3px 10px; border-radius:20px; background:${cl.bg}; color:${cl.color}; border:1px solid ${cl.color}33; white-space:nowrap;">
                  ${cl.icon} ${escapeHtml(rule.campo || '')}
                </span>
              </td>
              <td style="font-size:0.8rem; font-weight:600; color:#334155; max-width:180px;">${escapeHtml(rule.valor || '')}</td>
              <td style="font-size:0.8rem; max-width:140px; color:#475569;">${rule.processo ? escapeHtml(rule.processo) : '<span style="color:#94a3b8; font-size:0.72rem;">—</span>'}</td>
              <td style="font-size:0.8rem; max-width:160px; color:#475569;">${rule.subprocesso ? escapeHtml(rule.subprocesso) : '<span style="color:#94a3b8; font-size:0.72rem;">—</span>'}</td>
              <td>${transHtml}</td>
              <td style="max-width:160px;">${tagsHtml}</td>
              <td style="max-width:260px;">${notasHtml}</td>
              <td style="text-align:center; white-space:nowrap;">
                <button onclick="defEditRule('${rule.id}')" style="display:inline-flex; align-items:center; gap:4px; padding:5px 10px; font-size:0.7rem; font-weight:700; color:#6366f1; background:rgba(99,102,241,0.08); border:1px solid rgba(99,102,241,0.2); border-radius:7px; cursor:pointer; transition:all 0.15s; margin-right:4px;" onmouseover="this.style.background='rgba(99,102,241,0.15)'" onmouseout="this.style.background='rgba(99,102,241,0.08)'">
                  ✏️ Editar
                </button>
                <button onclick="defDeleteRule('${rule.id}', this.closest('tr').dataset.valor)" style="display:inline-flex; align-items:center; gap:4px; padding:5px 10px; font-size:0.7rem; font-weight:700; color:#ef4444; background:rgba(239,68,68,0.06); border:1px solid rgba(239,68,68,0.15); border-radius:7px; cursor:pointer; transition:all 0.15s;" onmouseover="this.style.background='rgba(239,68,68,0.12)'" onmouseout="this.style.background='rgba(239,68,68,0.06)'">
                  🗑️ Apagar
                </button>
              </td>
            </tr>`;
        }).join('');
    }

    function defOpenModal(rule = null) {
        defEditingRuleId = rule ? rule.id : null;
        document.getElementById('def-modal-title').textContent = rule ? 'Editar Regra de Contexto' : 'Nova Regra de Contexto';
        document.getElementById('def-rule-id').value      = rule ? rule.id : '';
        document.getElementById('def-rule-campo').value          = rule ? rule.campo : 'IT SALSA - Categoria SAP';
        document.getElementById('def-rule-valor').value          = rule ? rule.valor : '';
        document.getElementById('def-rule-nome-parametro').value = rule ? rule.nome_parametro : '';
        document.getElementById('def-rule-processo').value       = rule ? rule.processo : '';
        document.getElementById('def-rule-subprocesso').value    = rule ? rule.subprocesso : '';
        document.getElementById('def-rule-transacao').value      = rule ? rule.transacao_sap : '';
        document.getElementById('def-rule-tags').value           = rule ? rule.tags : '';
        document.getElementById('def-rule-notas').value          = rule ? rule.notas : '';
        const modal = document.getElementById('def-rule-modal');
        if (modal) { modal.style.display = 'flex'; setTimeout(() => modal.querySelector('div').style.opacity = '1', 10); }
    }

    function defCloseModal() {
        const modal = document.getElementById('def-rule-modal');
        if (modal) modal.style.display = 'none';
        defEditingRuleId = null;
    }

    async function defSaveRule() {
        const campo          = (document.getElementById('def-rule-campo')?.value          || '').trim();
        const valor          = (document.getElementById('def-rule-valor')?.value          || '').trim();
        const nomeParametro  = (document.getElementById('def-rule-nome-parametro')?.value || '').trim();
        const processo       = (document.getElementById('def-rule-processo')?.value       || '').trim();
        const subprocesso    = (document.getElementById('def-rule-subprocesso')?.value    || '').trim();
        const transac        = (document.getElementById('def-rule-transacao')?.value      || '').trim();
        const tags           = (document.getElementById('def-rule-tags')?.value           || '').trim();
        const notas          = (document.getElementById('def-rule-notas')?.value          || '').trim();

        if (!nomeParametro || !campo || !valor) {
            showToast('Os campos "Nome do parâmetro", "Campo JIRA" e "Valor" são obrigatórios.', 'error');
            return;
        }

        const btn = document.getElementById('def-modal-save-btn');
        if (btn) { btn.disabled = true; btn.textContent = 'A guardar...'; }

        try {
            const isEdit = !!defEditingRuleId;
            const url    = isEdit ? `/api/agent/rules/${defEditingRuleId}` : '/api/agent/rules';
            const method = isEdit ? 'PUT' : 'POST';

            const res = await fetch(url, {
                method,
                cache: 'no-store',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    campo,
                    valor,
                    nome_parametro: nomeParametro,
                    processo,
                    subprocesso,
                    transacao_sap: transac,
                    notas,
                    tags,
                }),
            });
            if (!res.ok) {
                const err = await res.json();
                throw new Error(err.detail || 'Erro ao guardar regra');
            }
            showToast(isEdit ? 'Regra actualizada com sucesso!' : 'Regra criada com sucesso!', 'success');
            defCloseModal();
            await defLoadRules();
        } catch (e) {
            showToast('Erro: ' + e.message, 'error');
        } finally {
            if (btn) { btn.disabled = false; btn.innerHTML = '&#x1F4BE; Guardar Regra'; }
        }
    }

    async function defEditRule(ruleId) {
        try {
            const res = await fetch('/api/agent/rules', { cache: 'no-store' });
            const data = await res.json();
            const rule = (data.rules || []).find(r => r.id === ruleId);
            if (rule) defOpenModal(rule);
        } catch (e) {
            showToast('Erro ao carregar regra: ' + e.message, 'error');
        }
    }

    async function defDeleteRule(ruleId, valor) {
        if (!confirm(`Tem a certeza que deseja eliminar a regra "${valor}"?`)) return;
        try {
            const res = await fetch(`/api/agent/rules/${ruleId}`, { method: 'DELETE', cache: 'no-store' });
            if (!res.ok) throw new Error('Falha ao eliminar regra');
            showToast('Regra eliminada.', 'success');
            defLoadRules();
        } catch (e) {
            showToast('Erro: ' + e.message, 'error');
        }
    }

    // Close modal on backdrop click
    document.addEventListener('click', e => {
        const modal = document.getElementById('def-rule-modal');
        if (modal && e.target === modal) defCloseModal();
    });

    // ═══════════════════════════════════════════════════════════════
    //  SAP AGENT – Filter Sidebar Logic
    // ═══════════════════════════════════════════════════════════════

    async function saLoadTicketList() {
        const listEl    = document.getElementById('sa-ticket-list');
        const loadingEl = document.getElementById('sa-ticket-list-loading');

        try {
            // Reuse jiraTickets if already loaded, otherwise fetch
            let tickets = (typeof jiraTickets !== 'undefined' && jiraTickets.length > 0)
                ? jiraTickets
                : await (async () => {
                    const r = await fetch('/api/jira/tickets?limit=500&exclude_closed=false');
                    if (!r.ok) throw new Error('Falha ao carregar tickets');
                    const d = await r.json();
                    return d.tickets || [];
                })();

            saAllTickets = tickets;
            saPopulateFilters(tickets);
            saApplyFilters();
        } catch (e) {
            if (loadingEl) {
                loadingEl.innerHTML = '<div style="color:#ef4444; font-size:0.75rem;">&#x26A0; Erro ao carregar tickets</div>';
            }
        }
    }

    function saPopulateFilters(tickets) {
        const statusSet   = new Set();
        const typeSet     = new Set();
        const streamSet   = new Set();
        const assigneeSet = new Set();

        tickets.forEach(t => {
            if (t.status)   statusSet.add(t.status);
            if (t.ticket_type) typeSet.add(t.ticket_type);
            if (t.stream)   streamSet.add(t.stream);
            if (t.assignee) assigneeSet.add(t.assignee);
        });

        function fillSelect(id, values, placeholder) {
            const el = document.getElementById(id);
            if (!el) return;
            const current = el.value;
            el.innerHTML = `<option value="">${placeholder}</option>`;
            [...values].sort().forEach(v => {
                const opt = document.createElement('option');
                opt.value = v;
                opt.textContent = v;
                if (v === current) opt.selected = true;
                el.appendChild(opt);
            });
        }

        fillSelect('sa-filter-status',   statusSet,   'Todos os status');
        fillSelect('sa-filter-type',     typeSet,     'Todos os tipos');
        fillSelect('sa-filter-stream',   streamSet,   'Todos os streams');
        fillSelect('sa-filter-assignee', assigneeSet, 'Todos os responsáveis');
    }

    function saApplyFilters() {
        const search   = (document.getElementById('sa-filter-search')?.value   || '').toLowerCase().trim();
        const status   = (document.getElementById('sa-filter-status')?.value   || '');
        const type     = (document.getElementById('sa-filter-type')?.value     || '');
        const stream   = (document.getElementById('sa-filter-stream')?.value   || '');
        const assignee = (document.getElementById('sa-filter-assignee')?.value || '');

        saFilteredTickets = saAllTickets.filter(t => {
            if (status   && t.status      !== status)   return false;
            if (type     && t.ticket_type !== type)     return false;
            if (stream   && t.stream      !== stream)   return false;
            if (assignee && t.assignee    !== assignee) return false;
            if (search) {
                const haystack = `${t.key || ''} ${t.summary || ''}`.toLowerCase();
                if (!haystack.includes(search)) return false;
            }
            return true;
        });

        saRenderTicketList(saFilteredTickets);

        const countEl = document.getElementById('sa-filter-count');
        if (countEl) {
            countEl.textContent = saFilteredTickets.length === saAllTickets.length
                ? `${saAllTickets.length} ticket${saAllTickets.length !== 1 ? 's' : ''}`
                : `${saFilteredTickets.length} de ${saAllTickets.length} tickets`;
        }
    }

    function saClearFilters() {
        ['sa-filter-search', 'sa-filter-status', 'sa-filter-type', 'sa-filter-stream', 'sa-filter-assignee'].forEach(id => {
            const el = document.getElementById(id);
            if (el) el.value = '';
        });
        saApplyFilters();
    }

    function saRenderTicketList(tickets) {
        const listEl    = document.getElementById('sa-ticket-list');
        const loadingEl = document.getElementById('sa-ticket-list-loading');
        if (!listEl) return;

        if (loadingEl) loadingEl.style.display = 'none';

        // Remove previously rendered items (keep loading placeholder)
        listEl.querySelectorAll('.sa-ticket-item').forEach(el => el.remove());

        if (tickets.length === 0) {
            const empty = document.createElement('div');
            empty.className = 'sa-ticket-item';
            empty.style.cssText = 'padding: 20px; text-align: center; color: #94a3b8; font-size: 0.75rem;';
            empty.textContent = 'Nenhum ticket corresponde aos filtros.';
            listEl.appendChild(empty);
            return;
        }

        // Status colour map (same as JIRA tickets page)
        const statusColors = {
            'In Review':    { bg: 'rgba(59,130,246,0.1)',  color: '#3b82f6', border: 'rgba(59,130,246,0.25)' },
            'Work In Progress': { bg: 'rgba(245,158,11,0.1)', color: '#f59e0b', border: 'rgba(245,158,11,0.25)' },
            'Reopened':     { bg: 'rgba(239,68,68,0.1)',   color: '#ef4444', border: 'rgba(239,68,68,0.25)' },
            'Waiting for Customer': { bg: 'rgba(107,114,128,0.1)', color: '#6b7280', border: 'rgba(107,114,128,0.25)' },
            'Waiting for Specialized Support': { bg: 'rgba(139,92,246,0.1)', color: '#8b5cf6', border: 'rgba(139,92,246,0.25)' },
            'Done':         { bg: 'rgba(16,185,129,0.1)',  color: '#10b981', border: 'rgba(16,185,129,0.25)' },
        };

        tickets.forEach(ticket => {
            const key     = ticket.key     || '';
            const summary = ticket.summary || '';
            const status  = ticket.status  || '';
            const type    = ticket.ticket_type || '';
            const isActive = key === saActiveTicketKey;

            const sc = statusColors[status] || { bg: 'rgba(100,116,139,0.08)', color: '#64748b', border: 'rgba(100,116,139,0.2)' };
            const isIncident = (type || '').toLowerCase().includes('incident');

            const item = document.createElement('div');
            item.className = 'sa-ticket-item';
            item.dataset.key = key;
            item.style.cssText = [
                'padding: 10px 14px',
                'border-bottom: 1px solid #f1f5f9',
                'cursor: pointer',
                'transition: background 0.15s, transform 0.1s',
                isActive ? 'background: rgba(99,102,241,0.08); border-left: 3px solid #6366f1;' : 'border-left: 3px solid transparent;',
            ].join(';');

            item.innerHTML = `
                <div style="display:flex; align-items:center; justify-content:space-between; gap:6px; margin-bottom:4px;">
                    <span style="font-size:0.72rem; font-weight:800; color:#6366f1; letter-spacing:0.02em; white-space:nowrap;">${key}</span>
                    <span style="font-size:0.62rem; font-weight:700; padding:2px 7px; border-radius:20px; background:${sc.bg}; color:${sc.color}; border:1px solid ${sc.border}; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:100px;">${status}</span>
                </div>
                <div style="font-size:0.73rem; color:#475569; line-height:1.35; overflow:hidden; display:-webkit-box; -webkit-line-clamp:2; -webkit-box-orient:vertical;">${summary}</div>
                ${isIncident ? '<div style="margin-top:4px;"><span style="font-size:0.6rem; font-weight:700; padding:1px 6px; border-radius:10px; background:rgba(239,68,68,0.1); color:#ef4444; border:1px solid rgba(239,68,68,0.2);">INCIDENT</span></div>' : ''}
            `;

            item.addEventListener('mouseenter', () => {
                if (!isActive) item.style.background = 'rgba(99,102,241,0.04)';
            });
            item.addEventListener('mouseleave', () => {
                if (!isActive) item.style.background = '';
            });
            item.addEventListener('click', () => saSelectTicket(key));

            listEl.appendChild(item);
        });
    }

    function saSelectTicket(key) {
        // Update active highlight
        saActiveTicketKey = key;
        document.querySelectorAll('.sa-ticket-item').forEach(el => {
            const isThis = el.dataset.key === key;
            el.style.background    = isThis ? 'rgba(99,102,241,0.08)' : '';
            el.style.borderLeft    = isThis ? '3px solid #6366f1' : '3px solid transparent';
        });

        // Fill the ticket key input and trigger analysis
        const input = document.getElementById('sa-ticket-key');
        if (input) {
            input.value = key;
            // Smooth scroll to top of right column
            const resultCard = document.getElementById('sa-result-card');
            if (resultCard) resultCard.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }
        saRunAnalysis();
    }

    function saRenderPreview(ticketKey, details) {
        const card = document.getElementById('sa-result-card');
        if (!card) return;

        const sig = details.signal_preview || {};
        const matches = Array.isArray(details.context_matches) ? details.context_matches : [];
        const firstMatch = matches.length > 0 ? matches[0] : null;

        const categoriaVal = String(details.categoria_sap || '').trim();
        const categBadgeHtml = categoriaVal
            ? ` <span style="display:inline-flex;align-items:center;gap:4px;font-size:0.7rem;font-weight:700;padding:3px 9px;border-radius:20px;background:rgba(245,158,11,0.12);color:#f59e0b;border:1px solid rgba(245,158,11,0.3);white-space:nowrap;vertical-align:middle;">
                    <svg width="10" height="10" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" style="flex-shrink:0;"><path d="M20.59 13.41l-7.17 7.17a2 2 0 0 1-2.83 0L2 12V2h10l8.59 8.59a2 2 0 0 1 0 2.82z"/><line x1="7" y1="7" x2="7.01" y2="7"/></svg>
                    IT SALSA - Categoria SAP &rarr; ${escapeHtml(categoriaVal)}
                </span>`
            : '';
        document.getElementById('sa-result-title').innerHTML = `Pr&eacute;-an&aacute;lise do Ticket&nbsp;&mdash;&nbsp;<a href="${jiraBase}/browse/${ticketKey}" target="_blank" style="color: var(--primary); text-decoration: none; font-weight: 800;">${ticketKey}</a>${categBadgeHtml}`;

        const badge = document.getElementById('sa-confidence-badge');
        badge.textContent = 'PREVIA DO TICKET';
        badge.style.background = 'rgba(59,130,246,0.15)';
        badge.style.color = '#3b82f6';
        badge.style.border = '1px solid rgba(59,130,246,0.3)';

        const signalsList = document.getElementById('sa-signals-list');
        signalsList.innerHTML = '';

        const fields = [
            { label: 'Transacao', val: sig.transaction || (firstMatch && firstMatch.transacao_sap) || null },
            { label: 'Programa/Classe', val: sig.program || null },
            { label: 'Mensagem SAP', val: sig.message_id ? `${sig.message_id} ${sig.message_number || ''}`.trim() : null },
            { label: 'Empresa', val: sig.company_code || null },
            { label: 'Documento', val: sig.document_number || null },
            { label: 'Exercicio', val: sig.fiscal_year || null },
            { label: 'Job', val: sig.job_name || null },
            { label: 'Utilizador', val: sig.user || null },
            { label: 'Categoria SAP', val: details.categoria_sap || null },
        ];

        if (firstMatch && firstMatch.nome_parametro) {
            fields.push({ label: 'Regra de contexto', val: firstMatch.nome_parametro });
        }

        fields.forEach(f => {
            const displayVal = f.val
                ? `<span style="font-weight:600; color:var(--text-primary);">${escapeHtml(f.val)}</span>`
                : '<span style="color:var(--text-secondary); font-style:italic;">nao identificada</span>';
            signalsList.innerHTML += `<div style="font-size: 0.8rem; border-bottom: 1px solid rgba(255,255,255,0.02); padding-bottom: 6px;">
                <div style="color:var(--text-secondary); font-size:0.72rem; font-weight:600; text-transform:uppercase; margin-bottom: 2px;">${f.label}</div>
                <div>${displayVal}</div>
            </div>`;
        });

        document.getElementById('sa-attachment-texts-container').style.display = 'none';
        document.getElementById('sa-attachment-texts').textContent = '';

        const evidencesList = document.getElementById('sa-evidences-list');
        evidencesList.innerHTML = '';
        const previewEvidences = [
            {
                name: 'Leitura do ticket',
                details: 'Os sinais acima foram preenchidos a partir do texto do ticket antes da validacao SAP.',
            },
            {
                name: firstMatch ? 'Regra de contexto aplicada' : 'Validacao SAP pendente',
                details: firstMatch
                    ? `A regra "${firstMatch.nome_parametro || 'Sem nome'}" foi usada para enriquecer a previa antes do login SAP.`
                    : 'O cockpit vai agora abrir a sessao SAP e validar os sinais acima em modo leitura.',
            },
        ];

        previewEvidences.forEach(e => {
            evidencesList.innerHTML += `<div style="font-size:0.8rem; display:flex; align-items:flex-start; gap:8px; margin-bottom: 6px;">
                <span>&bull;</span>
                <div>
                    <strong style="color:var(--text-primary);">${escapeHtml(e.name)}</strong>:
                    <span style="color:var(--text-secondary);">${escapeHtml(e.details)}</span>
                </div>
            </div>`;
        });

        document.getElementById('sa-possible-cause').textContent = 'Pre-leitura concluida. A causa provavel sera refinada depois da validacao no SAP.';
        document.getElementById('sa-proposed-solution').textContent = 'Os sinais identificados no ticket ja foram preenchidos. A seguir o agente valida os dados em SAP, em modo leitura.';
        document.getElementById('sa-suggested-tests').textContent = '1. Aguardar a conclusao da leitura SAP.\n2. Comparar os sinais extraidos do ticket com as evidencias validadas no SAP.';

        card.style.display = 'block';
    }

    async function saRunAnalysis() {
        const input = document.getElementById('sa-ticket-key');
        if (!input) return;
        const key = input.value.trim().toUpperCase();
        if (!key) {
            showToast('Por favor, introduza a chave do ticket JIRA.', 'error');
            return;
        }

        const btn = document.getElementById('sa-btn-analyze');
        const card = document.getElementById('sa-result-card');
        const detailsBox = document.getElementById('sa-ticket-description-box');
        const detailsText = document.getElementById('sa-ticket-description-text');
        if (card) card.style.display = 'none';

        if (btn) {
            btn.disabled = true;
            btn.innerHTML = `
                <svg class="spinner" width="14" height="14" viewBox="0 0 50 50" style="animation: rotate 2s linear infinite; margin-right: 8px; display: inline-block; vertical-align: middle;">
                    <circle class="path" cx="25" cy="25" r="20" fill="none" stroke="currentColor" stroke-width="5" stroke-linecap="round" style="stroke-dasharray: 1, 150; stroke-dashoffset: 0; animation: dash 1.5s ease-in-out infinite;"></circle>
                </svg>
                <span>A analisar...</span>
            `;
        }

        try {
            // 1. Buscar descricao do ticket antes da validacao SAP
            if (detailsBox) {
                detailsBox.style.display = 'none';
            }
            if (detailsText) {
                detailsText.textContent = 'A carregar descricao...';
            }

            let preview = null;
            try {
                const previewRes = await fetch(`/api/jira/tickets/${encodeURIComponent(key)}/details`, { cache: 'no-store' });
                const previewData = await previewRes.json().catch(() => ({}));
                if (!previewRes.ok) {
                    throw new Error(previewData.detail || `Falha ao consultar o Jira (HTTP ${previewRes.status}).`);
                }
                preview = previewData;
            } catch (previewError) {
                throw new Error(`Não foi possível receber as informações do Jira: ${previewError.message}`);
            }

            if (preview) {
                const previewDesc = String(preview.description || '').trim();
                const previewSumm = String(preview.summary || '').trim();

                saTicketSummary = previewSumm;
                saTicketDescription = previewDesc;

                if (detailsBox) {
                    detailsBox.style.display = previewDesc ? 'block' : 'none';
                }
                if (detailsText) {
                    detailsText.textContent = previewDesc || '';
                }

                saRenderPreview(key, preview);

                if (saChatTicketKey === key) {
                    saInitChat(key, previewSumm, previewDesc);
                }
            }

            // 2. Lancar analise SAP
            const res = await fetch(`/api/sap-agent/analyze/${encodeURIComponent(key)}`, { method: 'POST' });
            if (!res.ok) {
                const err = await res.json();
                throw new Error(err.detail || 'Falha ao iniciar análise.');
            }
            const data = await res.json();
            const jobId = data.job_id;

            // Começar a fazer polling do job
            let attempts = 0;
            const maxAttempts = 45; // 90 segundos máximo
            const interval = setInterval(async () => {
                attempts++;
                if (attempts > maxAttempts) {
                    clearInterval(interval);
                    if (btn) {
                        btn.disabled = false;
                        btn.innerHTML = '<span>🔍 Analisar</span>';
                    }
                    showToast('Tempo limite de análise esgotado. Confirme se o worker Windows está ligado.', 'error');
                    return;
                }

                try {
                    const jobRes = await fetch(`/api/jobs/${encodeURIComponent(jobId)}`);
                    if (!jobRes.ok) return;
                    const job = await jobRes.json();

                    if (job.state === 'succeeded') {
                        clearInterval(interval);
                        if (btn) {
                            btn.disabled = false;
                            btn.innerHTML = '<span>🔍 Analisar</span>';
                        }
                        showToast('Análise concluída com sucesso!', 'success');
                        saRenderResult(job.status);
                    } else if (job.state === 'failed') {
                        clearInterval(interval);
                        if (btn) {
                            btn.disabled = false;
                            btn.innerHTML = '<span>🔍 Analisar</span>';
                        }
                        showToast('Erro durante a análise do Agente SAP.', 'error');
                        saRenderError(job.status || 'Erro desconhecido');
                    }
                } catch (e) {
                    // Ignora erros temporários de rede no polling
                }
            }, 2000);

        } catch (e) {
            showToast('Erro: ' + e.message, 'error');
            if (btn) {
                btn.disabled = false;
                btn.innerHTML = '<span>🔍 Analisar</span>';
            }
        }
    }

    function saRenderResult(statusJson) {
        const card = document.getElementById('sa-result-card');
        if (!card) return;

        try {
            const report = JSON.parse(statusJson);
            
            // 1. Título e Confiança
            document.getElementById('sa-result-title').innerHTML = `Relatório de Análise — <a href="${jiraBase}/browse/${report.ticket_key}" target="_blank" style="color: var(--primary); text-decoration: none; font-weight: 800;">${report.ticket_key}</a>`;
            const badge = document.getElementById('sa-confidence-badge');
            badge.textContent = `Confiança: ${report.confidence.toUpperCase()}`;
            if (report.confidence === 'alta') {
                badge.style.background = 'rgba(16,185,129,0.15)';
                badge.style.color = '#10b981';
                badge.style.border = '1px solid rgba(16,185,129,0.3)';
            } else if (report.confidence === 'média') {
                badge.style.background = 'rgba(245,158,11,0.15)';
                badge.style.color = '#f59e0b';
                badge.style.border = '1px solid rgba(245,158,11,0.3)';
            } else {
                badge.style.background = 'rgba(239,68,68,0.15)';
                badge.style.color = '#ef4444';
                badge.style.border = '1px solid rgba(239,68,68,0.3)';
            }

            // 2. Sinais identificados
            const signalsList = document.getElementById('sa-signals-list');
            signalsList.innerHTML = '';
            const sig = report.signal || {};
            const fields = [
                { label: 'Transação', val: sig.transaction ? (sig.transaction_description ? `${sig.transaction} (${sig.transaction_description})` : sig.transaction) : null },
                { label: 'Programa/Classe', val: sig.program ? (sig.program_description ? `${sig.program} (${sig.program_description})` : sig.program) : null },
                { label: 'Mensagem SAP', val: sig.message_id ? `${sig.message_id} ${sig.message_number || ''}` : null },
                { label: 'Empresa', val: sig.company_code },
                { label: 'Documento', val: sig.document_number },
                { label: 'Exercício', val: sig.fiscal_year },
                { label: 'Job', val: sig.job_name },
                { label: 'Utilizador', val: sig.user },
                { label: 'Anexos', val: report.ticket_attachments && report.ticket_attachments.length > 0 ? report.ticket_attachments.join(', ') : null }
            ];
            fields.forEach(f => {
                const displayVal = f.val ? `<span style="font-weight:600; color:var(--text-primary);">${escapeHtml(f.val)}</span>` : '<span style="color:var(--text-secondary); font-style:italic;">não identificada</span>';
                signalsList.innerHTML += `<div style="font-size: 0.8rem; border-bottom: 1px solid rgba(255,255,255,0.02); padding-bottom: 6px;">
                    <div style="color:var(--text-secondary); font-size:0.72rem; font-weight:600; text-transform:uppercase; margin-bottom: 2px;">${f.label}</div>
                    <div>${displayVal}</div>
                </div>`;
            });

            // Attachment texts
            const attTexts = report.ticket_attachment_texts || [];
            if (attTexts.length > 0) {
                document.getElementById('sa-attachment-texts-container').style.display = 'block';
                document.getElementById('sa-attachment-texts').textContent = attTexts.join('\n\n');
            } else {
                document.getElementById('sa-attachment-texts-container').style.display = 'none';
                document.getElementById('sa-attachment-texts').textContent = '';
            }

            // 3. Evidências
            const evidencesList = document.getElementById('sa-evidences-list');
            evidencesList.innerHTML = '';
            const evs = report.evidences || [];
            if (evs.length === 0) {
                evidencesList.innerHTML = '<div style="font-size:0.8rem; color:var(--text-secondary); font-style:italic;">Nenhuma evidência recolhida.</div>';
            } else {
                evs.forEach(e => {
                    let dot = '';
                    if (e.status === 'ok') dot = '🟢';
                    else if (e.status === 'warning') dot = '🟡';
                    else dot = '🔴';
                    evidencesList.innerHTML += `<div style="font-size:0.8rem; display:flex; align-items:flex-start; gap:8px; margin-bottom: 6px;">
                        <span>${dot}</span>
                        <div>
                            <strong style="color:var(--text-primary);">${escapeHtml(e.name)}</strong>: 
                            <span style="color:var(--text-secondary);">${escapeHtml(e.details)}</span>
                        </div>
                    </div>`;
                });
            }

            // 4. Possível Causa, Solução e Testes
            document.getElementById('sa-possible-cause').textContent = report.probable_cause || 'Sem diagnóstico de causa.';
            document.getElementById('sa-proposed-solution').textContent = report.proposed_solution || 'Sem solução proposta.';
            
            const testsList = report.tests_to_execute || [];
            document.getElementById('sa-suggested-tests').textContent = testsList.length > 0 ? testsList.map((t, i) => `${i+1}. ${t}`).join('\n') : 'Sem testes sugeridos.';

            card.style.display = 'block';
            saInitChat(report.ticket_key);

        } catch (err) {
            saRenderError('Falha ao processar relatório da análise: ' + err.message);
        }
    }

    function saRenderError(errMsg) {
        const card = document.getElementById('sa-result-card');
        if (!card) return;
        
        document.getElementById('sa-result-title').textContent = 'Falha na Análise';
        const badge = document.getElementById('sa-confidence-badge');
        badge.textContent = 'ERRO';
        badge.style.background = 'rgba(239,68,68,0.15)';
        badge.style.color = '#ef4444';
        badge.style.border = '1px solid rgba(239,68,68,0.3)';

        document.getElementById('sa-signals-list').innerHTML = '';
        document.getElementById('sa-evidences-list').innerHTML = '';
        
        document.getElementById('sa-possible-cause').innerHTML = `<span style="color:#ef4444; font-weight:600;">Ocorreu um erro ao processar o ticket:</span>\n${escapeHtml(errMsg)}`;
        document.getElementById('sa-proposed-solution').textContent = 'Por favor, valide se o JIRA está acessível, se a chave do ticket está correta e se a conexão SAP está configurada adequadamente no arquivo .env.';
        document.getElementById('sa-suggested-tests').textContent = '1. Verificar conexão de rede.\n2. Analisar logs detalhados do worker no PowerShell.';

        card.style.display = 'block';
        const inputKey = (document.getElementById('sa-ticket-key').value || '').trim().toUpperCase();
        saInitChat(inputKey || 'Ticket');
    }

    let saChatHistory = [];
    let saChatTicketKey = "";
    let saTicketSummary = "";
    let saTicketDescription = "";

    async function saInitChat(ticketKey, summary, description) {
        saChatTicketKey = ticketKey;
        saChatHistory = [];
        const messagesDiv = document.getElementById('sa-chat-messages');
        if (!messagesDiv) return;

        // Usar valores passados ou os guardados globalmente
        const summ = (summary || saTicketSummary || '').trim();
        const desc = (description || saTicketDescription || '').trim();

        messagesDiv.innerHTML = "";

        // Se não temos descrição do ticket ainda, mostrar mensagem estática simples e aguardar
        if (!summ && !desc) {
            const waitBubble = document.createElement('div');
            waitBubble.className = "chat-msg-bubble chat-msg-bot";
            waitBubble.innerHTML = `A carregar contexto do ticket <strong>${ticketKey}</strong>...`;
            messagesDiv.appendChild(waitBubble);
            return;
        }

        // Mostrar bubble de "a pensar..." enquanto a IA processa
        const loadingBubble = document.createElement('div');
        loadingBubble.className = "chat-msg-bubble chat-msg-bot chat-msg-loading";
        loadingBubble.innerHTML = '<span style="display:inline-flex;align-items:center;gap:6px;"><span style="font-size:1rem">🤖</span> A analisar o pedido do ticket...</span>';
        messagesDiv.appendChild(loadingBubble);
        messagesDiv.scrollTop = messagesDiv.scrollHeight;

        // Construir a primeira mensagem automática com o contexto do ticket
        let primeiroMensagem = 'Com base no pedido deste ticket JIRA, o que devemos fazer em SAP?';
        if (summ || desc) {
            const partes = [];
            if (summ) partes.push(`Motivo de abertura: ${summ}`);
            if (desc) partes.push(`Pedido do utilizador:\n${desc}`);
            primeiroMensagem = `${partes.join('\n\n')}\n\nCom base neste pedido, o que devemos fazer em SAP? Dá-me orientações concretas e práticas.`;
        }

        try {
            const payload = {
                ticket_key: ticketKey,
                message: primeiroMensagem,
                history: [],
                sap_query_enabled: false
            };

            const response = await fetch('/api/sap-agent/chat', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(payload)
            });

            if (loadingBubble.parentNode) messagesDiv.removeChild(loadingBubble);

            if (!response.ok) {
                const errData = await response.json();
                const detail = errData.detail || 'Falha de comunicação.';
                const is503 = response.status === 503 || detail.includes('503') || detail.includes('high demand') || detail.includes('UNAVAILABLE');
                const errBubble = document.createElement('div');
                errBubble.className = "chat-msg-bubble chat-msg-system";
                errBubble.innerHTML = is503
                    ? `⏳ <strong>A API de IA está temporariamente sobrecarregada.</strong> O servidor tentou automaticamente — por favor aguarda alguns segundos e clica em Tentar novamente.<br><br>
                       <button onclick="saInitChat(saChatTicketKey, saTicketSummary, saTicketDescription)" style="margin-top:6px;padding:5px 14px;border-radius:7px;border:none;background:linear-gradient(135deg,#3b82f6,#2563eb);color:#fff;font-size:0.78rem;font-weight:700;cursor:pointer;display:inline-flex;align-items:center;gap:6px;">
                         🔄 Tentar novamente
                       </button>`
                    : `❌ Erro ao gerar análise inicial: ${escapeHtml(detail)}<br><br>
                       <button onclick="saInitChat(saChatTicketKey, saTicketSummary, saTicketDescription)" style="margin-top:6px;padding:5px 14px;border-radius:7px;border:none;background:rgba(255,255,255,0.08);color:var(--text-primary);font-size:0.78rem;font-weight:600;cursor:pointer;border:1px solid rgba(255,255,255,0.12);">
                         🔄 Tentar novamente
                       </button>`;
                messagesDiv.appendChild(errBubble);
            } else {
                const data = await response.json();
                const reply = data.reply || "";

                const botBubble = document.createElement('div');
                botBubble.className = "chat-msg-bubble chat-msg-bot";
                let formatted = escapeHtml(reply)
                    .replace(/\n/g, '<br>')
                    .replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>')
                    .replace(/`([^`]+)`/g, '<code>$1</code>');
                botBubble.innerHTML = formatted;
                messagesDiv.appendChild(botBubble);

                // Guardar no histórico para contexto nas mensagens seguintes
                saChatHistory.push({ role: "user", text: primeiroMensagem });
                saChatHistory.push({ role: "model", text: reply });
            }
        } catch (e) {
            if (loadingBubble.parentNode) messagesDiv.removeChild(loadingBubble);
            const errBubble = document.createElement('div');
            errBubble.className = "chat-msg-bubble chat-msg-system";
            errBubble.innerHTML = `⚠️ Falha de rede: <em>${escapeHtml(e.message)}</em><br><br>
                <button onclick="saInitChat(saChatTicketKey, saTicketSummary, saTicketDescription)" style="margin-top:6px;padding:5px 14px;border-radius:7px;border:none;background:rgba(255,255,255,0.08);color:var(--text-primary);font-size:0.78rem;font-weight:600;cursor:pointer;border:1px solid rgba(255,255,255,0.12);">
                  🔄 Tentar novamente
                </button>`;
            messagesDiv.appendChild(errBubble);
        }

        messagesDiv.scrollTop = messagesDiv.scrollHeight;
    }

    async function saSendChatMessage() {
        const input = document.getElementById('sa-chat-input');
        const btn = document.getElementById('sa-chat-btn-send');
        const messagesDiv = document.getElementById('sa-chat-messages');
        if (!input || !messagesDiv || !saChatTicketKey) return;

        const message = input.value.trim();
        if (!message) return;

        // Render user message
        const userBubble = document.createElement('div');
        userBubble.className = "chat-msg-bubble chat-msg-user";
        userBubble.textContent = message;
        messagesDiv.appendChild(userBubble);
        
        input.value = "";
        messagesDiv.scrollTop = messagesDiv.scrollHeight;

        input.disabled = true;
        if (btn) btn.disabled = true;

        // Detectar intenção SAP para mostrar loading contextual
        const sapGuiPatterns = /\b(entr[ae]\s+na?|abr[ae]|pesquisa|pesquise|consulta|consulte|mostra|mostre|vai para|vá para)\b.{0,50}\b(tabela|transaction|se16n|se16|ko03|me23n|fb03|ekko|aufk|bkpf|ekpo|anla|prps)\b/i;
        const sapObjectPatterns = /\b(entr[ae]|analisa|analise|verifica|verifique|vai|vá|abre|veja|ver|mostra|mostre|pedido|ordem|consulta|consulte)\b.{0,50}\b(\d{7,12}|pedido|ordem|po|imobilizado|documento|wbs)\b/i;
        const isSapIntent = sapGuiPatterns.test(message) || sapObjectPatterns.test(message) || /\b\d{7,12}\b/.test(message);

        const loadingBubble = document.createElement('div');
        loadingBubble.className = "chat-msg-bubble chat-msg-bot chat-msg-loading";
        loadingBubble.innerHTML = isSapIntent
            ? '<span style="display:inline-flex;align-items:center;gap:6px;"><span style="font-size:1rem">🔌</span> A consultar SAP em tempo real...</span>'
            : 'A pensar...';
        messagesDiv.appendChild(loadingBubble);
        messagesDiv.scrollTop = messagesDiv.scrollHeight;

        try {
            const payload = {
                ticket_key: saChatTicketKey,
                message: message,
                history: saChatHistory,
                sap_query_enabled: true
            };

            const response = await fetch('/api/sap-agent/chat', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(payload)
            });

            if (loadingBubble.parentNode) {
                messagesDiv.removeChild(loadingBubble);
            }

            if (!response.ok) {
                const errData = await response.json();
                const errBubble = document.createElement('div');
                errBubble.className = "chat-msg-bubble chat-msg-system";
                errBubble.textContent = `Erro: ${errData.detail || 'Falha ao obter resposta do assistente.'}`;
                messagesDiv.appendChild(errBubble);
            } else {
                const data = await response.json();
                const reply = data.reply || "";

                // === SAP GUI Action: o worker irá executar no SAP ===
                if (data.waiting_sap && data.job_id) {
                    // Mostrar bubble inicial com spinner de execução SAP
                    const sapBubble = document.createElement('div');
                    sapBubble.className = "chat-msg-bubble chat-msg-bot";
                    sapBubble.innerHTML = `
                        <span style="display:inline-flex;align-items:center;gap:8px;margin-bottom:8px;">
                            <span style="display:inline-flex;align-items:center;gap:4px;background:rgba(234,179,8,0.15);border:1px solid rgba(234,179,8,0.3);border-radius:6px;padding:2px 8px;font-size:0.72rem;color:#fbbf24;font-weight:700;">
                                ⚙️ SAP GUI
                            </span>
                        </span><br>
                        <strong>${escapeHtml(reply.replace(/\*\*(.*?)\*\*/g, '$1'))}</strong>
                        <div id="sap-job-status-${data.job_id}" style="margin-top:10px;color:var(--text-muted);font-size:0.8rem;">
                            <span class="chat-loading-dots">⏳ A aguardar o worker SAP</span>
                        </div>`;
                    messagesDiv.appendChild(sapBubble);

                    saChatHistory.push({ role: "user", text: message });

                    // Iniciar polling para o resultado
                    saStartJobPolling(data.job_id, sapBubble, saChatHistory);
                    return;
                }

                // === Resposta de texto normal do Gemini ===
                const botBubble = document.createElement('div');
                botBubble.className = "chat-msg-bubble chat-msg-bot";

                // Badge "📊 Dados SAP" quando a resposta menciona dados reais
                const hasSapData = reply.includes('📊 Dados reais lidos do SAP') || reply.includes('📌 Orientação de consulta SAP');
                let badge = '';
                if (hasSapData) {
                    badge = '<span style="display:inline-flex;align-items:center;gap:4px;background:rgba(59,130,246,0.15);border:1px solid rgba(59,130,246,0.3);border-radius:6px;padding:2px 7px;font-size:0.72rem;color:#60a5fa;margin-bottom:8px;font-weight:600;">📊 Dados lidos do SAP</span><br>';
                }
                
                let formatted = escapeHtml(reply)
                    .replace(/\n/g, '<br>')
                    .replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>')
                    .replace(/`([^`]+)`/g, '<code>$1</code>');
                botBubble.innerHTML = badge + formatted;
                messagesDiv.appendChild(botBubble);

                saChatHistory.push({ role: "user", text: message });
                saChatHistory.push({ role: "model", text: reply });
            }
        } catch (e) {
            if (loadingBubble.parentNode) {
                messagesDiv.removeChild(loadingBubble);
            }
            const errBubble = document.createElement('div');
            errBubble.className = "chat-msg-bubble chat-msg-system";
            errBubble.textContent = `Falha de rede: ${e.message}`;
            messagesDiv.appendChild(errBubble);
        } finally {
            input.disabled = false;
            if (btn) btn.disabled = false;
            input.focus();
            messagesDiv.scrollTop = messagesDiv.scrollHeight;
        }
    }

    function saClearChatHistory() {
        if (confirm("Tem a certeza que deseja limpar o histórico de conversção deste ticket?")) {
            saInitChat(saChatTicketKey);
        }
    }

    // ── SAP Job Polling ──────────────────────────────────────────────────────

    async function saStartJobPolling(jobId, bubble, history) {
        const statusDiv = document.getElementById(`sap-job-status-${jobId}`);
        const messagesDiv = document.getElementById('sa-chat-messages');
        const MAX_POLLS = 30; // 30 × 2s = 60s máximo
        let polls = 0;

        const interval = setInterval(async () => {
            polls++;
            try {
                const r = await fetch(`/api/sap-agent/chat-job/${jobId}`);
                if (!r.ok) {
                    clearInterval(interval);
                    if (statusDiv) statusDiv.innerHTML = '❌ Erro ao verificar job SAP.';
                    return;
                }
                const job = await r.json();

                if (job.state === 'succeeded') {
                    clearInterval(interval);
                    const sapResultText = job.result_text || '';
                    const sapRows = job.rows || [];

                    // Atualizar a bubble com o resultado
                    if (statusDiv) {
                        let resultHtml = '';
                        if (sapRows.length > 0) {
                            resultHtml = saSapTableHtml(sapRows, job.description || '');
                        } else if (sapResultText) {
                            resultHtml = `<div style="margin-top:10px;padding:10px;background:rgba(0,0,0,0.1);border-radius:8px;font-size:0.8rem;">${
                                escapeHtml(sapResultText).replace(/\n/g, '<br>').replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>')
                            }</div>`;
                        } else {
                            resultHtml = '<div style="margin-top:8px;color:var(--text-muted);">Execução concluída (sem dados para mostrar).</div>';
                        }

                        statusDiv.innerHTML = `
                            <div style="margin-top:6px;display:inline-flex;align-items:center;gap:4px;background:rgba(34,197,94,0.15);border:1px solid rgba(34,197,94,0.3);border-radius:6px;padding:2px 8px;font-size:0.72rem;color:#4ade80;font-weight:600;">
                                ✅ Executado no SAP GUI
                            </div>
                            ${resultHtml}`;
                    }

                    // Guardar no histórico do chat
                    history.push({ role: "model", text: sapResultText || 'Ação SAP executada com sucesso.' });
                    if (messagesDiv) messagesDiv.scrollTop = messagesDiv.scrollHeight;

                } else if (job.state === 'failed') {
                    clearInterval(interval);
                    if (statusDiv) {
                        statusDiv.innerHTML = `<div style="color:#f87171;margin-top:8px;">❌ Erro SAP: ${escapeHtml(job.error || 'Falha desconhecida')}</div>`;
                    }
                    history.push({ role: "model", text: `Erro ao executar no SAP: ${job.error || 'Falha desconhecida'}` });

                } else if (polls >= MAX_POLLS) {
                    clearInterval(interval);
                    if (statusDiv) statusDiv.innerHTML = '⏰ Timeout: o worker SAP não respondeu em 60 segundos.';
                } else {
                    // Ainda em progressão
                    const dots = '.'.repeat((polls % 3) + 1);
                    if (statusDiv) statusDiv.innerHTML = `<span class="chat-loading-dots">⏳ A executar no SAP GUI${dots}</span>`;
                }
            } catch (err) {
                clearInterval(interval);
                if (statusDiv) statusDiv.innerHTML = `❌ Falha de rede ao verificar job: ${escapeHtml(err.message)}`;
            }
        }, 2000);
    }

    function saSapTableHtml(rows, description) {
        if (!rows || rows.length === 0) return '';
        const cols = Object.keys(rows[0]);
        const headerRow = cols.map(c => `<th style="padding:4px 8px;background:rgba(255,255,255,0.06);border-bottom:1px solid var(--border);font-size:0.72rem;font-weight:700;white-space:nowrap;">${escapeHtml(c)}</th>`).join('');
        const dataRows = rows.map(row =>
            `<tr style="border-bottom:1px solid rgba(255,255,255,0.04);">${
                cols.map(c => `<td style="padding:3px 8px;font-size:0.72rem;white-space:nowrap;">${escapeHtml(String(row[c] || ''))}</td>`).join('')
            }</tr>`
        ).join('');

        return `
            <div style="margin-top:10px;overflow-x:auto;border-radius:8px;border:1px solid var(--border);">
                <div style="padding:6px 10px;background:rgba(59,130,246,0.1);border-bottom:1px solid var(--border);font-size:0.72rem;color:#60a5fa;font-weight:600;">
                    📊 ${escapeHtml(description || 'Dados SAP')} — ${rows.length} linha(s)
                </div>
                <div style="overflow-x:auto;">
                    <table style="width:100%;border-collapse:collapse;">
                        <thead><tr>${headerRow}</tr></thead>
                        <tbody>${dataRows}</tbody>
                    </table>
                </div>
            </div>`;
    }

    // ── Event delegation for Reply-to-customer toggle (avoids inline onclick escaping) ──
    document.addEventListener('click', function(e) {
        const el = e.target.closest('.js-reply-toggle');
        if (!el) return;
        e.preventDefault();
        const key      = el.dataset.key;
        const expandId = el.dataset.expandId;
        if (key && expandId) toggleReplyExpand(key, expandId);
    });

    // ── Event delegation for Reply-to-customer save button ──
    document.addEventListener('click', function(e) {
        const el = e.target.closest('.js-reply-save');
        if (!el) return;
        e.preventDefault();
        const key      = el.dataset.key;
        const expandId = el.dataset.expandId;
        if (key && expandId) saveReplyComment(key, expandId);
    });

    // ── Premium Tooltip for Ticket Description on Hover ──
    const ticketDescriptionCache = {};
    let tooltipTimeout = null;
    let activeTooltipKey = null;

    // Create global tooltip element
    const tooltipEl = document.createElement('div');
    tooltipEl.className = 'premium-tooltip';
    tooltipEl.style.position = 'absolute';
    tooltipEl.style.display = 'none';
    tooltipEl.style.zIndex = '99999';
    tooltipEl.style.pointerEvents = 'none';
    document.body.appendChild(tooltipEl);

    document.addEventListener('DOMContentLoaded', () => {
        const ticketsTable = document.getElementById('jira-tickets-table');
        if (!ticketsTable) return;

        ticketsTable.addEventListener('mouseover', (e) => {
            const link = e.target.closest('.summary-link');
            if (!link) return;

            const key = link.getAttribute('data-key');
            if (!key) return;

            if (tooltipTimeout) {
                clearTimeout(tooltipTimeout);
                tooltipTimeout = null;
            }

            activeTooltipKey = key;

            // Calculate position
            const rect = link.getBoundingClientRect();
            const tooltipWidth = 400;
            let left = window.scrollX + rect.left;
            if (rect.left + tooltipWidth > window.innerWidth) {
                left = window.scrollX + window.innerWidth - tooltipWidth - 20;
            }
            tooltipEl.style.left = `${left}px`;
            tooltipEl.style.top = `${window.scrollY + rect.bottom + 8}px`;
            tooltipEl.style.display = 'block';

            if (ticketDescriptionCache[key] !== undefined) {
                tooltipEl.textContent = ticketDescriptionCache[key] || 'Sem descrição disponível.';
            } else {
                tooltipEl.innerHTML = `
                    <div style="display: flex; align-items: center; gap: 8px; color: #9ca3af;">
                        <svg class="spinner" width="12" height="12" viewBox="0 0 50 50" style="animation: spin 1s linear infinite; display: inline-block;">
                            <circle class="path" cx="25" cy="25" r="20" fill="none" stroke="currentColor" stroke-width="5" stroke-linecap="round" style="stroke-dasharray: 1, 150; stroke-dashoffset: 0; animation: dash 1.5s ease-in-out infinite;"></circle>
                        </svg>
                        <span>A carregar descrição...</span>
                    </div>
                `;

                fetch(`/api/jira/tickets/${encodeURIComponent(key)}/details`)
                    .then(async r => {
                        const data = await r.json().catch(() => ({}));
                        if (!r.ok) throw new Error(data.detail || `Erro HTTP ${r.status}`);
                        return data;
                    })
                    .then(d => {
                        if (activeTooltipKey !== key) return;
                        const desc = d && d.description ? d.description.trim() : null;
                        ticketDescriptionCache[key] = desc || '';
                        tooltipEl.textContent = ticketDescriptionCache[key] || 'Sem descrição disponível.';
                    })
                    .catch(err => {
                        if (activeTooltipKey !== key) return;
                        tooltipEl.textContent = `Erro ao carregar descrição: ${err.message}`;
                    });
            }
        });

        ticketsTable.addEventListener('mouseout', (e) => {
            const link = e.target.closest('.summary-link');
            if (!link) return;

            activeTooltipKey = null;
            tooltipTimeout = setTimeout(() => {
                tooltipEl.style.display = 'none';
            }, 100);
        });
    });

    // =========================================================================
    // SALSA IT AGENT - MODAL & CONTROLLER (FASE 1)
    // =========================================================================

    let currentSalsaModalKey = null;

    window.openSalsaDiagnosticModal = async function(ticketKey, ticketSummary) {
        currentSalsaModalKey = ticketKey;
        const modal = document.getElementById('salsa-agent-diagnostic-modal');
        if (!modal) return;

        modal.style.display = 'flex';

        const elKey = document.getElementById('salsa-modal-ticket-key');
        const elSummary = document.getElementById('salsa-modal-ticket-summary');
        const elLoading = document.getElementById('salsa-modal-loading');
        const elContent = document.getElementById('salsa-modal-content');

        if (elKey) elKey.textContent = ticketKey;
        if (elSummary) elSummary.textContent = ticketSummary || 'Sem sumário disponível';
        if (elLoading) elLoading.style.display = 'block';
        if (elContent) elContent.style.display = 'none';

        try {
            // First check existing analysis or execute passively
            let res = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(ticketKey)}/analysis`);
            let data = null;
            if (res.ok) {
                data = await res.json();
            } else if (res.status === 404) {
                // Not analyzed yet: trigger passive analysis
                const runRes = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(ticketKey)}/analyze`, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ force_reanalyze: false })
                });
                if (runRes.ok) {
                    data = await runRes.json();
                }
            }

            if (data && data.analysis) {
                renderSalsaModalData(data.analysis);
            } else {
                throw new Error('Não foi possível obter o resultado da análise.');
            }

            // Para todos os processos: validar sempre se existem anexos (xlsx), registar evidência e mostrar conteúdo.
            refreshSalsaTicketAttachments(ticketKey);
        } catch (err) {
            if (elLoading) elLoading.style.display = 'none';
            if (elContent) elContent.style.display = 'flex';
            const intentEl = document.getElementById('salsa-modal-intent');
            const justEl = document.getElementById('salsa-modal-justification');
            if (intentEl) intentEl.textContent = 'Erro ao processar análise';
            if (justEl) justEl.textContent = err.message || 'Falha de comunicação';
        }
    };

    // Inicia um job e espera o resultado (mesmo padrão de polling usado nas outras consultas).
    async function runSalsaJob(startUrl, body, pollUrl) {
        const started = await fetch(startUrl, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
            body: JSON.stringify(body)
        }).then(async (r) => {
            const data = await r.json().catch(() => ({}));
            if (!r.ok) throw new Error(data.detail || 'Falha ao iniciar a operação.');
            return data;
        });
        const deadline = Date.now() + 120000;
        while (Date.now() < deadline) {
            await new Promise((resolve) => setTimeout(resolve, ASI_PFCG_POLL_INTERVAL_MS));
            const poll = await fetch(pollUrl(started.job_id), { headers: { 'Accept': 'application/json' } })
                .then((r) => r.json().catch(() => ({})));
            if (poll.state === 'pending' || poll.state === 'running') continue;
            if (poll.state !== 'succeeded') throw new Error(poll.message || 'A operação falhou.');
            return { jobId: started.job_id, result: poll.result || {} };
        }
        throw new Error('Tempo esgotado a aguardar o SAP.');
    }

    // Criação de utilizador: copia os roles ATIVOS do utilizador de referência, faz preview em cada
    // ambiente e só depois de confirmação executa a criação (RFC BAPI_USER_CREATE1 via preview/confirm).
    // RESET_PASSWORD não precisa de referência, cargo nem departamento: bloqueia esses campos (fundo cinza claro).
    window.applySalsaReadOnlyForClassification = function(code) {
        const readOnly = code === 'RESET_PASSWORD';
        ['salsa-modal-input-ref-user', 'salsa-modal-input-cargo', 'salsa-modal-input-departamento'].forEach((id) => {
            const el = document.getElementById(id);
            if (!el) return;
            el.disabled = readOnly;
            el.style.background = readOnly ? '#f1f5f9' : '#ffffff';
            el.style.cursor = readOnly ? 'not-allowed' : '';
            el.title = readOnly ? 'Não necessário para reset de password' : '';
        });
        // O botão de criação não executa reset: enquanto o fluxo de reset não existe, fica desativado.
        const createBtn = document.getElementById('salsa-create-user-btn');
        if (createBtn && !isSalsaCadeiaTicket(currentSalsaModalKey) && !isSalsaFiOutrosTicket(currentSalsaModalKey)) {
            createBtn.textContent = readOnly ? 'Reset Password' : 'Criar utilizador';
            // Reset: RH preenchido + utilizador SAP validado (✓) + pelo menos um ambiente marcado.
            const samValid = (document.getElementById('salsa-sap-user-mark')?.textContent || '').startsWith('✓');
            const hasEnv = ['salsa-env-cb-prd', 'salsa-env-cb-qad', 'salsa-env-cb-dev'].some((id) => document.getElementById(id)?.checked);
            const hasRh = (document.getElementById('salsa-modal-input-hr-pernr')?.value || '').trim() !== '';
            createBtn.disabled = readOnly ? !(samValid && hasEnv && hasRh) : false;
            createBtn.onclick = readOnly ? () => window.resetSalsaPasswordFromTicket() : () => window.createSalsaUserFromTicket();
            createBtn.style.opacity = createBtn.disabled ? '0.5' : '';
            createBtn.style.cursor = createBtn.disabled ? 'not-allowed' : 'pointer';
        }
    };

    // Reset de password: redefine a password inicial (SAP_PASSE_PASSWD) em cada ambiente marcado.
    window.resetSalsaPasswordFromTicket = async function() {
        const ticketKey = currentSalsaModalKey;
        const status = document.getElementById('salsa-create-user-status');
        if (!ticketKey || !status) return;
        const setStatus = (text, color) => { status.textContent = text; status.style.color = color || '#475569'; };
        logSalsaCreate('reset_start', ticketKey);
        try {
            const analysisData = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(ticketKey)}/analysis`).then((r) => r.json());
            const ext = (analysisData.analysis || analysisData).extracted_data || {};
            const envs = Array.isArray(ext.sap_environment) ? ext.sap_environment : [];
            if (!ext.sap_user_id || !envs.length) throw new Error('Falta o utilizador SAP validado ou um ambiente marcado.');
            const done = [];
            for (const env of envs) {
                setStatus(`A redefinir password em ${env}...`);
                const res = await runSalsaJob(
                    '/api/salsa-it-agent/user/password/change',
                    { system: env, username: ext.sap_user_id },
                    (id) => `/api/salsa-it-agent/user/password/change/${encodeURIComponent(id)}`
                );
                if (!res.result.ok) throw new Error(`Reset em ${env}: ${res.result.message || 'falhou'}`);
                done.push(env);
            }
            logSalsaCreate('reset_ok', `${ext.sap_user_id} em ${done.join(', ')}`);
            setStatus(`Password redefinida em ${done.join(', ')}.`, '#15803d');
        } catch (err) {
            logSalsaCreate('reset_error', err.message || String(err));
            setStatus(err.message || 'Falha no reset de password.', '#dc2626');
        } finally {
            window.applySalsaReadOnlyForClassification('RESET_PASSWORD');
        }
    };

    // Regista etapas e erros do fluxo de criação no servidor (ficheiro salsa_create_user.log). Nunca bloqueia.
    function logSalsaCreate(event, detail) {
        try {
            fetch('/api/salsa-it-agent/client-log', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ ticket: currentSalsaModalKey || '', event: event, detail: String(detail || '') }),
                keepalive: true
            }).catch(() => {});
        } catch (e) { /* o log nunca interrompe o fluxo */ }
    }

    // Copia o log de criação de utilizador para a área de transferência (sem transferir ficheiro).
    window.copySalsaCreateLog = async function() {
        const status = document.getElementById('salsa-create-user-status');
        const setStatus = (text, color) => { if (status) { status.textContent = text; status.style.color = color || '#475569'; } };
        try {
            const res = await fetch('/api/salsa-it-agent/client-log', { cache: 'no-store' });
            if (!res.ok) throw new Error('Falha ao ler o log.');
            const text = await res.text();
            try {
                await navigator.clipboard.writeText(text);
            } catch (e) {
                const area = document.createElement('textarea');
                area.value = text;
                area.style.position = 'fixed';
                area.style.opacity = '0';
                document.body.appendChild(area);
                area.select();
                const ok = document.execCommand('copy');
                area.remove();
                if (!ok) throw new Error('Não foi possível copiar.');
            }
            setStatus(`Log copiado (${text.split('\n').filter(Boolean).length} linhas).`, '#15803d');
        } catch (error) {
            setStatus(error.message || 'Erro ao copiar o log.', '#dc2626');
        }
    };

    // Username SAP da referência: pesquisa por username e, se não encontrar, por primeiro/último nome.
    async function findSalsaRefUserForCreate(value) {
        const search = (type) => runSalsaJob(
            '/api/salsa-it-agent/user/search',
            { query: value, search_type: type, system: 'PRD' },
            (id) => `/api/salsa-it-agent/user/search/${encodeURIComponent(id)}`
        ).then((r) => r.result).catch(() => null);
        const target = value.toUpperCase();
        const byUser = await search('username');
        const match = byUser && byUser.ok ? byUser.users.find((u) => String(u.username || '').toUpperCase() === target) : null;
        if (match) return match.username;
        const byName = await search('name');
        if (byName && byName.ok && byName.users.length === 1) return byName.users[0].username;
        return null;
    }

    window.createSalsaUserFromTicket = async function() {
        const ticketKey = currentSalsaModalKey;
        const status = document.getElementById('salsa-create-user-status');
        const btn = document.getElementById('salsa-create-user-btn');
        if (!ticketKey || !status || !btn) return;
        const setStatus = (text, color) => { status.textContent = text; status.style.color = color || '#475569'; };
        logSalsaCreate('create_start', ticketKey);

        try {
            const analysisData = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(ticketKey)}/analysis`)
                .then((r) => r.json());
            const ext = (analysisData.analysis || analysisData).extracted_data || {};
            const envs = Array.isArray(ext.sap_environment) ? ext.sap_environment : [];
            const missing = [];
            if (!ext.sap_user_id) missing.push('Utilizador SAP');
            if (!ext.reference_user) missing.push('Utilizador de Referência');
            if (!ext.hr_first_name || !ext.hr_last_name) missing.push('Nome completo');
            if (!ext.hr_email) missing.push('E-mail');
            if (!ext.departamento) missing.push('Departamento');
            if (!envs.length) missing.push('Ambiente(s)');
            if (missing.length) {
                logSalsaCreate('validation_missing', missing.join(', '));
                setStatus('Falta preencher: ' + missing.join(', '), '#dc2626');
                return;
            }

            btn.disabled = true;
            setStatus('A pesquisar o utilizador de referência...');
            const refUsername = await findSalsaRefUserForCreate(ext.reference_user);
            logSalsaCreate('reference_resolved', (ext.reference_user || '') + ' -> ' + (refUsername || 'nao encontrado'));
            if (!refUsername) throw new Error('Utilizador de referência não encontrado.');

            setStatus('A ler os roles ativos de ' + refUsername + '...');
            const rolesJob = await runSalsaJob(
                '/api/salsa-it-agent/pfcg/user/roles',
                { username: refUsername, system: 'PRD' },
                (id) => `/api/salsa-it-agent/pfcg/user/roles/${encodeURIComponent(id)}`
            );
            if (!rolesJob.result.ok) throw new Error(rolesJob.result.message || 'Não foi possível ler os roles de referência.');
            const roles = (rolesJob.result.roles || []).filter((r) => r.assignment_status === 'ATIVO').map((r) => r.role);
            logSalsaCreate('roles_copied', roles.length + ' roles ativos de ' + refUsername);

            const previews = [];
            for (const env of envs) {
                setStatus(`Pré-visualização em ${env} (${roles.length} roles)...`);
                const prev = await runSalsaJob(
                    '/api/salsa-it-agent/user/create/rfc/preview',
                    {
                        system: env, username: ext.sap_user_id,
                        first_name: ext.hr_first_name,
                        last_name: String(ext.hr_last_name || '').trim().split(/\s+/).pop(),
                        email: ext.hr_email, department: ext.departamento, function: ext.cargo || '',
                        roles: roles, password: ''
                    },
                    (id) => `/api/salsa-it-agent/user/create/rfc/preview/${encodeURIComponent(id)}`
                );
                if (!prev.result.ok || prev.result.status !== 'PREVIEW_READY') {
                    throw new Error(`Pré-visualização ${env}: ${prev.result.message || 'falhou'}`);
                }
                previews.push({ env: env, previewJobId: prev.jobId });
            }

            // Sem pop-up: o clique em "Criar utilizador" já é a autorização; as pré-visualizações foram validadas acima.
            logSalsaCreate('create_confirmed_by_click', `${ext.sap_user_id} em ${envs.join(', ')}`);

            const done = [];
            for (const p of previews) {
                setStatus(`A criar em ${p.env}...`);
                const created = await runSalsaJob(
                    '/api/salsa-it-agent/user/create/rfc/confirm',
                    { preview_job_id: p.previewJobId },
                    (id) => `/api/salsa-it-agent/user/create/rfc/confirm/${encodeURIComponent(id)}`
                );
                if (!created.result.ok) throw new Error(`Criação em ${p.env}: ${created.result.message || 'falhou'}`);
                done.push(p.env);
            }
            logSalsaCreate('create_ok', done.join(', '));
            setStatus(`Criado em ${done.join(', ')}.`, '#15803d');

            // Credenciais iniciais no ticket (comentário público) e status Resolved.
            setStatus('A publicar credenciais e marcar Resolved...');
            const resolveJob = await runSalsaJob(
                `/api/salsa-it-agent/tickets/${encodeURIComponent(ticketKey)}/credentials/resolve`,
                { username: ext.sap_user_id },
                (id) => `/api/salsa-it-agent/tickets/credentials/resolve/${encodeURIComponent(id)}`
            );
            if (!resolveJob.result.ok) throw new Error(resolveJob.result.message || 'Falha ao publicar as credenciais.');
            logSalsaCreate('resolve_ok', 'credenciais publicadas e ticket Resolved');
            setStatus(`Criado em ${done.join(', ')}. Credenciais publicadas e ticket Resolved.`, '#15803d');
        } catch (err) {
            logSalsaCreate('error', (err && err.message ? err.message : String(err)) + ' | ' + (err && err.stack ? err.stack.split('\n').slice(0, 3).join(' / ') : ''));
            setStatus(err.message || 'Falha na criação do utilizador.', '#dc2626');
        } finally {
            btn.disabled = false;
        }
    };

    window.closeSalsaDiagnosticModal = function() {
        const modal = document.getElementById('salsa-agent-diagnostic-modal');
        if (modal) modal.style.display = 'none';
        currentSalsaModalKey = null;
    };

    window.triggerSalsaManualReanalyze = async function() {
        if (!currentSalsaModalKey) return;
        const elLoading = document.getElementById('salsa-modal-loading');
        const elContent = document.getElementById('salsa-modal-content');
        if (elLoading) elLoading.style.display = 'block';
        if (elContent) elContent.style.display = 'none';

        try {
            const res = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(currentSalsaModalKey)}/analyze`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ force_reanalyze: true })
            });
            if (!res.ok) throw new Error('Falha ao reanalisar ticket');
            const data = await res.json();
            if (data && data.analysis) {
                renderSalsaModalData(data.analysis);
            }
        } catch (err) {
            alert('Erro ao reanalisar: ' + err.message);
            if (elLoading) elLoading.style.display = 'none';
            if (elContent) elContent.style.display = 'flex';
        }
    };

    window.toggleSalsaEnvEditor = function() {
        const editor = document.getElementById('salsa-modal-env-editor');
        if (!editor) return;
        const isHidden = editor.style.display === 'none' || !editor.style.display;
        editor.style.display = isHidden ? 'block' : 'none';
    };

    window.saveSalsaSelectedEnvironments = async function() {
        if (!currentSalsaModalKey) return;
        const selected = [];
        if (document.getElementById('salsa-env-cb-prd')?.checked) selected.push('PRD');
        if (document.getElementById('salsa-env-cb-qad')?.checked) selected.push('QAD');
        if (document.getElementById('salsa-env-cb-dev')?.checked) selected.push('DEV');

        try {
            const res = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(currentSalsaModalKey)}/environments`, {
                method: 'PATCH',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ environments: selected })
            });
            if (!res.ok) throw new Error('Falha ao atualizar ambientes');
            const data = await res.json();
            if (data && data.analysis) {
                renderSalsaModalData(data.analysis);
            }
        } catch (err) {
            alert('Erro ao guardar ambiente: ' + err.message);
        }
    };

    const _salsaLastSavedFieldVals = {};
    window.saveSalsaExtractedField = async function(field, value) {
        if (!currentSalsaModalKey) return;
        const cleanVal = (value || '').trim();
        const cacheKey = `${currentSalsaModalKey}:${field}`;
        if (_salsaLastSavedFieldVals[cacheKey] === cleanVal) return;

        try {
            const res = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(currentSalsaModalKey)}/extracted-data`, {
                method: 'PATCH',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ field: field, value: cleanVal })
            });
            if (!res.ok) throw new Error('Falha ao atualizar ' + field);
            const data = await res.json();
            if (data && data.analysis) {
                _salsaLastSavedFieldVals[cacheKey] = cleanVal;
                renderSalsaModalData(data.analysis);
            }
        } catch (err) {
            console.error('Erro ao guardar campo:', err);
        }
    };

    // "S5887" = utilizador SAP (PERNR 5887); só dígitos = PERNR; letras = pesquisa por nome.
    function normalizeSalsaHrQuery(value) {
        const text = String(value || '').trim();
        const sapUser = text.match(/^[Ss](\d{1,8})$/);
        if (sapUser) return { body: { pernr: sapUser[1] }, label: text.toUpperCase() };
        if (/^\d{1,8}$/.test(text)) return { body: { pernr: text }, label: text };
        if (/^[A-Za-zÀ-ÿ' -]{2,60}$/.test(text)) return { body: { name: text }, label: text };
        return null;
    }

    function isSalsaModalRequestCurrent(ticketKey) {
        return Boolean(ticketKey) && currentSalsaModalKey === ticketKey;
    }

    async function fetchSalsaWithDeadline(url, options, deadline) {
        const remaining = deadline - Date.now();
        if (remaining <= 0) throw new Error('A consulta RH excedeu o tempo limite.');
        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(), remaining);
        try {
            return await fetch(url, { ...options, signal: controller.signal });
        } catch (error) {
            if (error && error.name === 'AbortError') {
                throw new Error('A consulta RH excedeu o tempo limite.');
            }
            throw error;
        } finally {
            clearTimeout(timer);
        }
    }

    // "adrian.gutierrez@salsajeans.com" -> "Adrian Gutierrez"
    function nameFromSalsaEmail(email) {
        const local = String(email || '').split('@')[0] || '';
        return local
            .split(/[._\-]+/)
            .filter(Boolean)
            .map(part => part.charAt(0).toUpperCase() + part.slice(1).toLowerCase())
            .join(' ');
    }

    const salsaRequesterSapCache = new Map();

    // Pesquisa read-only do solicitante por nome no RH; só mostra o utilizador SAP com resultado único.
    async function resolveSalsaRequesterSapUser(ticketKey, name, sapEl) {
        if (!sapEl || !name || name.trim().split(/\s+/).length < 2) return;
        if (salsaRequesterSapCache.has(name)) {
            sapEl.textContent = salsaRequesterSapCache.get(name);
            return;
        }
        const deadline = Date.now() + ASI_PFCG_POLL_TIMEOUT_MS;
        try {
            const startResponse = await fetchSalsaWithDeadline('/api/salsa-it-agent/user/create/hr-lookup', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ name })
            }, deadline);
            const startData = await startResponse.json().catch(() => ({}));
            if (!startResponse.ok || !startData.job_id) return;
            while (Date.now() < deadline) {
                await new Promise((resolve) => setTimeout(resolve, ASI_PFCG_POLL_INTERVAL_MS));
                const pollResponse = await fetchSalsaWithDeadline(`/api/salsa-it-agent/user/create/hr-lookup/${encodeURIComponent(startData.job_id)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                }, deadline);
                const pollData = await pollResponse.json().catch(() => ({}));
                if (pollData.state === 'pending' || pollData.state === 'running') continue;
                if (pollData.state !== 'succeeded') return;
                const hr = pollData.result || {};
                const username = hr.ok && hr.username ? String(hr.username) : '';
                salsaRequesterSapCache.set(name, username);
                if (username && isSalsaModalRequestCurrent(ticketKey) && sapEl.isConnected) sapEl.textContent = username;
                return;
            }
        } catch (error) {
            // Sem utilizador SAP mostrado; o nome continua visível.
        }
    }

    function isSalsaCadeiaTicket(ticketKey) {
        const t = jiraTickets.find(x => x.key === ticketKey);
        return String((t && t.process) || '').toLowerCase().includes('cadeias de pesquisa');
    }

    function isSalsaFiOutrosTicket(ticketKey) {
        const t = jiraTickets.find(x => x.key === ticketKey);
        return String((t && t.process) || '').toLowerCase().includes('fi outros');
    }

    function isSalsaClassificationValidForProcess(processName, classification) {
        const code = String(classification || '').toUpperCase().trim();
        if (!code) return false;
        const proc = String(processName || '').toLowerCase().trim();
        if (proc.includes('cadeias de pesquisa')) {
            return ['CRIAR_CADEIA_PESQUISA', 'ALTERAR_CADEIA_PESQUISA', 'ERRO_CADEIA_PESQUISA'].includes(code);
        }
        if (proc.includes('fi outros')) {
            return ['COMPENSACAO_CONTAS_OB74'].includes(code);
        }
        if (proc.includes('acessos') || proc === '28790') {
            return ['CREATE_USER', 'UNLOCK_USER', 'RESET_PASSWORD'].includes(code);
        }
        return false;
    }

    function updateSalsaAgentButtonAppearance(ticketKey, classification) {
        if (!ticketKey) return;
        const t = jiraTickets.find(x => x.key === ticketKey);
        if (t) t.salsa_classification = classification || '';
        const btn = document.querySelector(`.salsa-agent-btn[data-ticket-key="${CSS.escape(ticketKey)}"]`);
        if (!btn) return;
        const isValid = isSalsaClassificationValidForProcess(t ? t.process : '', classification);
        btn.dataset.salsaValid = isValid ? 'true' : 'false';
        btn.style.background = isValid
            ? 'linear-gradient(135deg, #6366f1, #4f46e5)'
            : 'linear-gradient(135deg, #94a3b8, #64748b)';
        btn.style.boxShadow = isValid
            ? '0 2px 5px rgba(99, 102, 241, 0.25)'
            : '0 2px 5px rgba(100, 116, 139, 0.2)';
    }

    window.handleSalsaClassificationChange = async function(value) {
        window.applySalsaReadOnlyForClassification(value);
        const ticketKey = currentSalsaModalKey;
        if (!ticketKey || !value) return;
        updateSalsaAgentButtonAppearance(ticketKey, value);
        try {
            const res = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(ticketKey)}/classification`, {
                method: 'PATCH',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ classification: value })
            });
            if (res.ok) {
                const data = await res.json().catch(() => ({}));
                if (data && data.analysis && isSalsaModalRequestCurrent(ticketKey)) {
                    renderSalsaModalData(data.analysis);
                    const attSummary = data.analysis.extracted_data && data.analysis.extracted_data.attachment_summary;
                    if (value === 'COMPENSACAO_CONTAS_OB74' && attSummary) {
                        validateSalsaOb74Evidence(ticketKey, attSummary);
                    }
                }
            }
        } catch (err) {
            console.error('Erro ao guardar classificação manual:', err);
        }
    };

    // Bloco do anexo (xlsx): apresenta o conteúdo em tabela para todos os processos que tenham anexos.
    function renderSalsaAttachmentCard(analysis) {
        const userCard = document.getElementById('salsa-card-user');
        if (!userCard || !userCard.parentNode) return;
        let card = document.getElementById('salsa-card-attachment');
        if (!card) {
            card = document.createElement('div');
            card.id = 'salsa-card-attachment';
            card.style.cssText = 'grid-column:1 / -1; width:100%; box-sizing:border-box; padding:10px 14px; background:#f8fafc; border:1px solid #f1f5f9; border-radius:10px;';
            userCard.parentNode.insertBefore(card, userCard);
        }
        const summary = (analysis && analysis.extracted_data && analysis.extracted_data.attachment_summary) || null;
        const files = ((summary && summary.files) || []).filter(f => f && !f.error);
        if (files.length === 0) {
            card.style.display = 'none';
            card.innerHTML = '';
            return;
        }
        const isCadeia = isSalsaCadeiaTicket(currentSalsaModalKey);
        const list = (distinct, key) => ((distinct && distinct[key]) || []).map(v => escapeHtml(v)).join(', ') || '-';
        const rows = files.map(f => {
            const d = f.distinct || {};
            const hiddenColumns = ['STATUS', 'MSG', 'ORIGINAL_SHEET', '_ORIGINAL_SHEET_'];
            const header = (f.header || []).filter(h => h && !hiddenColumns.includes(h));
            const ruleRows = (f.rows || []);
            const headLabels = { 'OPERAÇÃO EXTERNA': 'OE', 'SINAL (+/-)': '(+/-)' };
            const headCells = header.map(h => `<th style="text-align:left; padding:4px 6px; border-bottom:1px solid #e2e8f0; font-size:0.7rem; color:#64748b; white-space:nowrap;">${escapeHtml(headLabels[h] || h)}</th>`).join('');
            const bodyRows = ruleRows.map(r => `<tr>${header.map(h => `<td style="padding:4px 6px; border-bottom:1px solid #f1f5f9; font-size:0.74rem; color:#1e293b; white-space:nowrap;">${escapeHtml(r[h] || '')}</td>`).join('')}</tr>`).join('');
            const hasCadeiaMeta = isCadeia || Boolean(d['NOME CADEIA DE PESQUISA'] || d['BANCO']);
            const metaHtml = hasCadeiaMeta
                ? `<div><strong>Cadeia:</strong> ${list(d, 'NOME CADEIA DE PESQUISA')}</div>
                   <div><strong>Empresa:</strong> ${list(d, 'EMPRESA')} &nbsp; <strong>Banco:</strong> ${list(d, 'BANCO')}</div>
                   <div><strong>Regras:</strong> ${Number(f.rules || 0)}</div>`
                : `<div><strong>Registos:</strong> ${Number(f.rules || 0)}</div>`;
            return `<div style="margin-top:8px; font-size:0.82rem; color:#1e293b; line-height:1.5;">
                <div><strong>Ficheiro:</strong> ${escapeHtml(f.file || '')}${f.sheet ? ` (folha ${escapeHtml(f.sheet)})` : ''}</div>
                ${metaHtml}
                ${ruleRows.length ? `<div style="margin-top:8px; overflow-x:auto;"><table style="border-collapse:collapse; width:100%;"><thead><tr>${headCells}</tr></thead><tbody>${bodyRows}</tbody></table></div>` : ''}
            </div>`;
        }).join('');
        card.style.display = '';
        card.innerHTML = `<div style="font-size:12px; font-weight:700; color:#64748b; text-transform:uppercase; letter-spacing:0.05em;">Anexo do ticket (xlsx)</div>${rows}`;
    }

    function renderSalsaCadeiaValidationEvidence(evidences, missing) {
        const evList = document.getElementById('salsa-modal-evidences-list');
        const missList = document.getElementById('salsa-modal-missing-list');
        if (evList) {
            evList.innerHTML = evidences.length
                ? evidences.map(item => `<li>${escapeHtml(item)}</li>`).join('')
                : '<li>Nenhuma evidência registada</li>';
        }
        if (missList) {
            missList.innerHTML = missing.length
                ? missing.map(item => `<li>${escapeHtml(item)}</li>`).join('')
                : '<li style="color:#16a34a;">Nenhuma informação crítica em falta</li>';
        }
    }

    function setSalsaCadeiaFooterStatus(message, color = '#475569') {
        const status = document.getElementById('salsa-create-user-status');
        if (!status) return;
        status.textContent = message;
        status.style.color = color;
    }

    async function validateSalsaCadeiaEvidence(ticketKey, summary) {
        const files = ((summary && summary.files) || []).filter(file => file && !file.error);
        if (files.length !== 1) {
            renderSalsaCadeiaValidationEvidence([], ['Anexo XLSX inexistente ou inválido']);
            setSalsaCadeiaFooterStatus('Validação não concluída: anexo XLSX inexistente ou inválido.', '#dc2626');
            return;
        }
        const file = files[0];
        const evidences = [`Anexo XLSX identificado: ${file.file}${file.sheet ? ` (folha ${file.sheet})` : ''}`];
        renderSalsaCadeiaValidationEvidence(evidences, ['Validação SAP em curso']);
        setSalsaCadeiaFooterStatus('⏳ A validar TPAMA e T028P no SAP...');
        const excelPath = `${summary.folder}\\${file.file}`;
        try {
            const startRes = await fetch('/api/salsa-it-agent/otpm/validate', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ environment: 'DEV', excel_path: excelPath })
            });
            const startData = await startRes.json().catch(() => ({}));
            if (!startRes.ok || !startData.job_id) throw new Error(startData.detail || 'Job de validação indisponível');
            const deadline = Date.now() + 120000;
            while (Date.now() < deadline) {
                await new Promise(resolve => setTimeout(resolve, 2000));
                if (!isSalsaModalRequestCurrent(ticketKey)) return;
                const pollRes = await fetch(`/api/salsa-it-agent/otpm/validate/${encodeURIComponent(startData.job_id)}`, {
                    headers: { 'Accept': 'application/json' }
                });
                const pollData = await pollRes.json().catch(() => ({}));
                if (pollData.state === 'pending' || pollData.state === 'running') continue;
                if (!pollRes.ok || pollData.state !== 'succeeded') throw new Error(pollData.message || 'Validação RFC falhou');

                const missing = [];
                const result = pollData.result || {};
                const chains = result.chains || [];
                if (result.ok === false && chains.length === 0) {
                    missing.push(`Não foi possível validar no SAP: ${result.message || 'resultado inválido'}`);
                }
                for (const chain of chains) {
                    const panam = chain.panam || chain.raw_name || '-';
                    const tpamaStatus = String((chain.tpama && chain.tpama.status) || '');
                    if (tpamaStatus === 'EXISTE') evidences.push(`Cadeia existente na TPAMA: ${panam}`);
                    else if (tpamaStatus === 'ERRO RFC') missing.push(`Não foi possível validar no SAP a cadeia ${panam}`);
                    else missing.push(`Cadeia não existente na TPAMA: ${panam}`);

                    const t028pStatus = String((chain.t028p && chain.t028p.status) || '');
                    if (t028pStatus === 'ERRO RFC') {
                        missing.push(`Não foi possível validar no SAP as atribuições da cadeia ${panam}`);
                        continue;
                    }
                    for (const assignment of (chain.assignments || [])) {
                        const detail = `${panam} — Empresa ${assignment.empresa || '-'} / Banco ${assignment.banco || '-'} / Conta ${assignment.id_conta || '-'}`;
                        if (assignment.exists_in_sap) evidences.push(`Atribuição existente na T028P: ${detail}`);
                        else missing.push(`Atribuição não existente na T028P: ${detail}`);
                    }
                    for (const divergence of ((chain.t028p && chain.t028p.divergencias) || [])) {
                        missing.push(`Atribuição divergente na T028P: ${panam} — ${divergence}`);
                    }
                }
                renderSalsaCadeiaValidationEvidence(evidences, missing);
                setSalsaCadeiaFooterStatus('✓ Validação concluída.', '#15803d');
                return;
            }
            throw new Error('Tempo esgotado na validação SAP');
        } catch (error) {
            renderSalsaCadeiaValidationEvidence(evidences, [`Não foi possível validar no SAP: ${error.message || 'erro desconhecido'}`]);
            setSalsaCadeiaFooterStatus(`Validação não concluída: ${error.message || 'erro desconhecido'}`, '#dc2626');
        }
    }

    function applySalsaOb74StatusColumn(validatedRows) {
        const card = document.getElementById('salsa-card-attachment');
        if (!card || !Array.isArray(validatedRows) || validatedRows.length === 0) return;
        const table = card.querySelector('table');
        if (!table) return;
        const headerRow = table.querySelector('thead tr');
        const bodyRows = table.querySelectorAll('tbody tr');
        if (!headerRow || !bodyRows.length) return;

        let th = headerRow.querySelector('th[data-ob74-col="1"]');
        if (!th) {
            th = document.createElement('th');
            th.dataset.ob74Col = '1';
            th.style.cssText = 'text-align:left; padding:4px 6px; border-bottom:1px solid #e2e8f0; font-size:0.7rem; color:#64748b; white-space:nowrap;';
            th.textContent = 'SAP (TF123)';
            headerRow.appendChild(th);
        }

        bodyRows.forEach((tr, idx) => {
            const info = validatedRows[idx];
            let td = tr.querySelector('td[data-ob74-col="1"]');
            if (!td) {
                td = document.createElement('td');
                td.dataset.ob74Col = '1';
                td.style.cssText = 'padding:4px 6px; border-bottom:1px solid #f1f5f9; font-size:0.72rem; white-space:nowrap;';
                tr.appendChild(td);
            }
            if (!info) {
                td.textContent = '-';
                return;
            }
            if (info.action === 'CRIAR') {
                td.innerHTML = '<span style="display:inline-block; padding:1px 7px; border-radius:999px; font-weight:700; background:#dbeafe; color:#1d4ed8;">Criar</span>';
            } else if (info.action === 'MODIFICAR') {
                const diffTitle = (info.differences || [])
                    .map(d => `${d.field}: SAP=${d.sap_value || '(vazio)'} → Excel=${d.excel_value || '(vazio)'}`)
                    .join(' | ');
                td.innerHTML = `<span title="${escapeHtml(diffTitle)}" style="display:inline-block; padding:1px 7px; border-radius:999px; font-weight:700; background:#fef3c7; color:#b45309; cursor:help;">Modificar</span>`;
            } else {
                td.innerHTML = '<span style="display:inline-block; padding:1px 7px; border-radius:999px; font-weight:700; background:#dcfce7; color:#15803d;">Existe (Igual)</span>';
            }
        });
    }

    async function validateSalsaOb74Evidence(ticketKey, summary) {
        const files = ((summary && summary.files) || []).filter(file => file && !file.error);
        if (files.length !== 1) return;
        const file = files[0];
        const baseEvidence = `Anexo XLSX identificado: ${file.file}${file.sheet ? ` (folha ${file.sheet})` : ''}`;
        renderSalsaCadeiaValidationEvidence([baseEvidence], ['Validação RFC TF123 (OB74) em curso']);
        setSalsaCadeiaFooterStatus('⏳ A validar TF123 (OB74) no SAP (DEV)...');
        const excelPath = `${summary.folder}\\${file.file}`;
        try {
            const startRes = await fetch('/api/salsa-it-agent/ob74/validate', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ environment: 'DEV', excel_path: excelPath })
            });
            const startData = await startRes.json().catch(() => ({}));
            if (!startRes.ok || !startData.job_id) throw new Error(startData.detail || 'Job de validação OB74 indisponível');
            const deadline = Date.now() + 120000;
            while (Date.now() < deadline) {
                await new Promise(resolve => setTimeout(resolve, 2000));
                if (!isSalsaModalRequestCurrent(ticketKey)) return;
                const pollRes = await fetch(`/api/salsa-it-agent/ob74/validate/${encodeURIComponent(startData.job_id)}`, {
                    headers: { 'Accept': 'application/json' }
                });
                const pollData = await pollRes.json().catch(() => ({}));
                if (pollData.state === 'pending' || pollData.state === 'running') continue;
                if (!pollRes.ok || pollData.state !== 'succeeded') throw new Error(pollData.message || 'Validação RFC OB74 falhou');

                const result = pollData.result || {};
                const evidences = [baseEvidence];
                const missing = [];
                if (result.ok === false) {
                    missing.push(`Não foi possível validar TF123 no SAP: ${result.message || 'resultado inválido'}`);
                } else {
                    const s = result.summary || {};
                    const env = result.environment || 'DEV';
                    evidences.push(`Validação RFC TF123 (${env}): ${Number(s.sem_alteracao || 0)} igual(is), ${Number(s.modificar || 0)} para modificar, ${Number(s.criar || 0)} para criar`);
                    const rows = result.rows || [];
                    rows.forEach(r => {
                        const keyLabel = `${r.ktopl} / ${r.koart} / ${r.kont1_raw}–${r.kont2_raw}`;
                        if (r.action === 'CRIAR') {
                            evidences.push(`${keyLabel}: NÃO EXISTE na TF123 (CRIAR)`);
                        } else if (r.action === 'MODIFICAR') {
                            const diffStr = (r.differences || [])
                                .map(d => `${d.field}: ${d.sap_value || '∅'} → ${d.excel_value || '∅'}`)
                                .join(', ');
                            evidences.push(`${keyLabel}: DIVERGENTE na TF123 (MODIFICAR: ${diffStr})`);
                        } else {
                            evidences.push(`${keyLabel}: EXISTE IGUAL na TF123`);
                        }
                    });
                    applySalsaOb74StatusColumn(rows);
                }
                renderSalsaCadeiaValidationEvidence(evidences, missing);
                setSalsaCadeiaFooterStatus('Validação TF123 (OB74) concluída.', '#15803d');
                return;
            }
            throw new Error('Tempo esgotado a validar TF123 no SAP');
        } catch (error) {
            if (!isSalsaModalRequestCurrent(ticketKey)) return;
            renderSalsaCadeiaValidationEvidence([baseEvidence], [`Não foi possível validar TF123 no SAP: ${error.message || 'erro desconhecido'}`]);
            setSalsaCadeiaFooterStatus(`Validação OB74 não concluída: ${error.message || 'erro desconhecido'}`, '#dc2626');
        }
    }

    // Valida sempre se existem anexos (xlsx) no ticket via worker, regista evidência e apresenta o conteúdo.
    async function refreshSalsaTicketAttachments(ticketKey) {
        const deadline = Date.now() + 120000;
        const isCadeia = isSalsaCadeiaTicket(ticketKey);
        if (isCadeia) {
            setSalsaCadeiaFooterStatus('⏳ A ler o anexo do ticket...');
        } else {
            setSalsaCadeiaFooterStatus('⏳ A verificar anexos do ticket...');
        }
        try {
            const startRes = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(ticketKey)}/attachment-summary`, {
                method: 'POST', headers: { 'Accept': 'application/json' }
            });
            const startData = await startRes.json().catch(() => ({}));
            if (!startRes.ok || !startData.job_id) {
                if (!isCadeia) setSalsaCadeiaFooterStatus('');
                return;
            }
            let jobId = startData.job_id;
            while (Date.now() < deadline) {
                await new Promise((resolve) => setTimeout(resolve, 2000));
                if (!isSalsaModalRequestCurrent(ticketKey)) return;
                const pollRes = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(ticketKey)}/attachment-summary/${encodeURIComponent(jobId)}`, {
                    headers: { 'Accept': 'application/json' }
                });
                const pollData = await pollRes.json().catch(() => ({}));
                if (pollData.state === 'pending' || pollData.state === 'running') continue;
                if (pollData.state !== 'succeeded') {
                    if (isCadeia) {
                        setSalsaCadeiaFooterStatus('Validação não concluída: não foi possível ler o anexo.', '#dc2626');
                    } else {
                        setSalsaCadeiaFooterStatus('');
                    }
                    return;
                }
                const summary = pollData.summary;
                if (isCadeia) {
                    const res = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(ticketKey)}/analyze`, {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json' },
                        body: JSON.stringify({ force_reanalyze: true, attachment_job_id: jobId })
                    });
                    const data = await res.json().catch(() => ({}));
                    if (res.ok && data.analysis && isSalsaModalRequestCurrent(ticketKey)) {
                        renderSalsaModalData(data.analysis);
                        await validateSalsaCadeiaEvidence(ticketKey, summary);
                    }
                } else {
                    const res = await fetch(`/api/salsa-it-agent/tickets/${encodeURIComponent(ticketKey)}/attachment-summary`, {
                        method: 'PATCH',
                        headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                        body: JSON.stringify({ job_id: jobId })
                    });
                    const data = await res.json().catch(() => ({}));
                    if (res.ok && data.analysis && isSalsaModalRequestCurrent(ticketKey)) {
                        renderSalsaModalData(data.analysis);
                        if (data.analysis.classification === 'COMPENSACAO_CONTAS_OB74') {
                            await validateSalsaOb74Evidence(ticketKey, summary);
                            return;
                        }
                    }
                    setSalsaCadeiaFooterStatus('');
                }
                return;
            }
            if (!isCadeia) setSalsaCadeiaFooterStatus('');
        } catch (error) {
            if (isCadeia) {
                setSalsaCadeiaFooterStatus(`Validação não concluída: ${error.message || 'erro ao ler o anexo'}`, '#dc2626');
            } else {
                setSalsaCadeiaFooterStatus('');
            }
        }
    }

    // Cadeias de Pesquisa: anexo xlsx -> validação RFC -> Dry-Run -> execução OTPM (DEV).
    window.createSalsaCadeiaFromTicket = async function() {
        const ticketKey = currentSalsaModalKey;
        const btn = document.getElementById('salsa-create-user-btn');
        const status = document.getElementById('salsa-create-user-status');
        if (!ticketKey || !btn || !status) return;
        const setStatus = (text, color) => { status.textContent = text; status.style.color = color || '#475569'; };
        const enc = encodeURIComponent(ticketKey);
        logSalsaCreate('cadeia_start', ticketKey);
        const sleep = () => new Promise((resolve) => setTimeout(resolve, 2000));
        const postJson = async (url, body) => {
            const res = await fetch(url, {
                method: 'POST', headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify(body || {})
            });
            const data = await res.json().catch(() => ({}));
            if (!res.ok) throw new Error(data.detail || 'Pedido falhou.');
            return data;
        };
        const poll = async (url, timeoutMs = 300000) => {
            const deadline = Date.now() + timeoutMs;
            while (Date.now() < deadline) {
                await sleep();
                const data = await fetch(url, { headers: { 'Accept': 'application/json' } }).then((r) => r.json().catch(() => ({})));
                if (data.state !== 'pending' && data.state !== 'running') return data;
            }
            throw new Error('Tempo esgotado a aguardar o worker.');
        };
        btn.disabled = true;
        try {
            setStatus('A localizar o ficheiro do anexo...');
            const start = await postJson(`/api/salsa-it-agent/tickets/${enc}/attachment-summary`);
            const att = await poll(`/api/salsa-it-agent/tickets/${enc}/attachment-summary/${encodeURIComponent(start.job_id)}`);
            if (att.state !== 'succeeded') throw new Error(att.message || 'Resumo do anexo indisponível.');
            const files = ((att.summary && att.summary.files) || []).filter((f) => f && !f.error);
            if (files.length !== 1) throw new Error(`Esperado 1 ficheiro xlsx no anexo; encontrados ${files.length}.`);
            const excelPath = `${att.summary.folder}\\${files[0].file}`;

            setStatus('A validar cadeias via RFC...');
            const val = await postJson('/api/salsa-it-agent/otpm/validate', { environment: 'DEV', excel_path: excelPath });
            const valRes = await poll(`/api/salsa-it-agent/otpm/validate/${encodeURIComponent(val.job_id)}`);
            const vr = valRes.result || {};
            if (valRes.state !== 'succeeded' || !vr.ok) {
                const rfcErrors = (vr.chains || []).flatMap((c) => [c.tpama && c.tpama.status === 'ERRO RFC' ? c.tpama.message : '', c.t028p && c.t028p.status === 'ERRO RFC' ? c.t028p.message : '']).filter(Boolean);
                throw new Error(rfcErrors[0] || vr.message || valRes.message || 'Validação falhou.');
            }
            // Existência: cadeia (TPAMA) e atribuições (T028P). Só cria o que falta.
            const chains = vr.chains || [];
            const createChains = chains.filter((c) => c.action_needed === 'CRIAR_CADEIA_E_ATRIBUICOES').length;
            const assignCount = chains.reduce((n, c) => n + (c.assignments || []).filter((a) => a.action_needed !== 'NENHUMA').length, 0);
            if (createChains === 0 && assignCount === 0) {
                logSalsaCreate('cadeia_nothing_to_do', 'cadeia e atribuições já existem');
                setStatus('Cadeia e atribuições já existem. Nada a fazer.', '#15803d');
                return;
            }

            setStatus('A simular criação (Dry-Run)...');
            const dry = await postJson('/api/salsa-it-agent/otpm/dry-run', { environment: 'DEV', excel_path: excelPath });
            const dryRes = await poll(`/api/salsa-it-agent/otpm/dry-run/${encodeURIComponent(dry.job_id)}`);
            if (dryRes.state !== 'succeeded' || !dryRes.result || !dryRes.result.ok) {
                throw new Error((dryRes.result && dryRes.result.message) || dryRes.message || 'Dry-Run falhou.');
            }
            const actions = Number(dryRes.result.total_actions_needed || 0);
            setStatus('');
            const resumo = `${createChains} cadeia(s) e ${assignCount} atribuição(ões)`;
            logSalsaCreate('cadeia_auto_confirmed', `${resumo} em DEV a partir de ${files[0].file}`);
            setStatus('A executar criação no SAP (DEV)...');
            // Request: o worker procura a existente pela chave Jira; se não existir, cria com "{chave} - {título}".
            const ticketSummary = ((jiraTickets.find((t) => t.key === ticketKey)) || {}).summary || 'Cadeias de Pesquisa';
            const conf = await postJson('/api/salsa-it-agent/otpm/confirm', {
                dry_run_job_id: dry.job_id, request_number: '', request_description: `${ticketKey} - ${ticketSummary}`
            });
            const confRes = await poll(`/api/salsa-it-agent/otpm/confirm/${encodeURIComponent(conf.job_id)}`, 600000);
            if (confRes.state !== 'succeeded') throw new Error(confRes.message || 'Execução falhou.');
            logSalsaCreate('cadeia_ok', `${createChains} cadeia(s), ${assignCount} atribuição(ões) em DEV`);
            setStatus('Cadeias de pesquisa criadas em DEV.', '#15803d');
        } catch (error) {
            logSalsaCreate('error', error.message || 'Erro ao criar cadeias de pesquisa.');
            setStatus(error.message || 'Erro ao criar cadeias de pesquisa.', '#dc2626');
        } finally {
            btn.disabled = false;
        }
    };

    async function searchSalsaHrData() {
        if (!currentSalsaModalKey) return;
        const input = document.getElementById('salsa-modal-input-hr-pernr');
        const button = document.getElementById('salsa-modal-search-hr');
        const resultBox = document.getElementById('salsa-modal-hr-result');
        const query = normalizeSalsaHrQuery(input && input.value);
        if (!query) {
            // Mensagem no próprio modal (alert() pode ser bloqueado na app e a pesquisa parecer não reagir).
            if (resultBox) {
                resultBox.style.display = 'block';
                resultBox.style.color = '#dc2626';
                resultBox.textContent = 'Indique o nº de colaborador (ex.: 5887 ou S5887) ou o nome e apelido.';
            }
            if (input) input.focus();
            return;
        }

        const ticketKey = currentSalsaModalKey;
        const deadline = Date.now() + ASI_PFCG_POLL_TIMEOUT_MS;
        if (button) button.disabled = true;
        if (resultBox) {
            resultBox.style.display = 'block';
            resultBox.style.color = '#475569';
            resultBox.textContent = 'A pesquisar dados no RH (PRD)...';
        }

        try {
            const startResponse = await fetchSalsaWithDeadline('/api/salsa-it-agent/user/create/hr-lookup', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify(query.body)
            }, deadline);
            const startData = await startResponse.json().catch(() => ({}));
            if (!startResponse.ok || !startData.job_id) {
                throw new Error(startData.detail || 'Não foi possível iniciar a consulta RH.');
            }

            while (Date.now() < deadline) {
                await new Promise((resolve) => setTimeout(resolve, ASI_PFCG_POLL_INTERVAL_MS));
                const pollResponse = await fetchSalsaWithDeadline(`/api/salsa-it-agent/user/create/hr-lookup/${encodeURIComponent(startData.job_id)}`, {
                    method: 'GET',
                    headers: { 'Accept': 'application/json' }
                }, deadline);
                const pollData = await pollResponse.json().catch(() => ({}));
                if (!pollResponse.ok) throw new Error(pollData.detail || 'Falha ao consultar o estado do RH.');
                if (pollData.state === 'pending' || pollData.state === 'running') continue;
                if (pollData.state === 'failed') throw new Error(pollData.message || 'A consulta RH falhou.');

                const hr = pollData.result || {};
                if (!hr.ok) throw new Error(hr.message || `Colaborador ${query.label} não encontrado no RH.`);
                const saveResponse = await fetchSalsaWithDeadline(`/api/salsa-it-agent/tickets/${encodeURIComponent(ticketKey)}/hr-data`, {
                    method: 'PATCH',
                    headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                    body: JSON.stringify({ job_id: startData.job_id })
                }, deadline);
                const saved = await saveResponse.json().catch(() => ({}));
                if (!saveResponse.ok || !saved.analysis) {
                    throw new Error(saved.detail || 'Não foi possível guardar os dados RH no ticket.');
                }
                if (isSalsaModalRequestCurrent(ticketKey)) renderSalsaModalData(saved.analysis);
                return;
            }
            throw new Error('A consulta RH excedeu o tempo limite.');
        } catch (error) {
            if (resultBox && isSalsaModalRequestCurrent(ticketKey)) {
                resultBox.style.display = 'block';
                resultBox.style.color = '#dc2626';
                resultBox.textContent = error.message || 'Não foi possível consultar o RH.';
            }
        } finally {
            if (button && isSalsaModalRequestCurrent(ticketKey)) button.disabled = false;
        }
    }

    // CA Acessos: só CREATE_USER, UNLOCK_USER e RESET_PASSWORD. FI Extracto Cadeias de Pesquisa: só as 4 de cadeia. FI Outros: opções manuais + SEM_CONTEXTO. A classificação atual fica sempre visível.
    function applySalsaClassificationOptions(current) {
        const select = document.getElementById('salsa-modal-classification-code');
        if (!select) return;
        // FI Extracto Cadeias de Pesquisa e FI Outros: o cartão de dados de utilizador RH/referência não se aplica.
        const ticketForCard = jiraTickets.find(t => t.key === currentSalsaModalKey);
        const cardProcessLower = String((ticketForCard && ticketForCard.process) || '').toLowerCase().trim();
        const isCadeiaCard = cardProcessLower.includes('cadeias de pesquisa');
        const isFiOutrosCard = cardProcessLower.includes('fi outros');
        const userCard = document.getElementById('salsa-card-user');
        if (userCard) userCard.style.display = (isCadeiaCard || isFiOutrosCard) ? 'none' : '';
        // Cadeias: botão cria cadeias (OTPM). FI Outros: sem botão de execução por enquanto.
        const footerBtn = document.getElementById('salsa-create-user-btn');
        if (footerBtn && isFiOutrosCard) {
            footerBtn.style.display = 'none';
        } else if (footerBtn && isCadeiaCard) {
            footerBtn.style.display = '';
            footerBtn.textContent = 'Criar Cadeia de Pesquisa';
            footerBtn.onclick = () => window.createSalsaCadeiaFromTicket();
            footerBtn.disabled = false;
            footerBtn.style.opacity = '';
            footerBtn.style.cursor = 'pointer';
        } else if (footerBtn) {
            footerBtn.style.display = '';
            if (footerBtn.textContent === 'Criar Cadeia de Pesquisa') {
                footerBtn.textContent = 'Criar utilizador';
                footerBtn.onclick = () => window.createSalsaUserFromTicket();
                footerBtn.disabled = false;
                footerBtn.style.opacity = '';
                footerBtn.style.cursor = 'pointer';
            }
        }
        if (!window.salsaClassificationMasterOptions) {
            window.salsaClassificationMasterOptions = Array.from(select.options).map(o => ({ value: o.value, text: o.textContent }));
        }
        const ticket = jiraTickets.find(t => t.key === currentSalsaModalKey);
        const processLower = String((ticket && ticket.process) || '').toLowerCase().trim();
        const isCadeiaPesquisa = processLower.includes('cadeias de pesquisa');
        const isFiOutros = processLower.includes('fi outros');
        const restricted = processLower.includes('acessos') || processLower === '28790';
        const allowed = ['CREATE_USER', 'UNLOCK_USER', 'RESET_PASSWORD'];
        const allowedCadeia = ['CRIAR_CADEIA_PESQUISA', 'ALTERAR_CADEIA_PESQUISA', 'ERRO_CADEIA_PESQUISA', 'SEM_CONTEXTO'];
        const allowedFiOutros = ['COMPENSACAO_CONTAS_OB74', 'SEM_CONTEXTO'];
        const options = window.salsaClassificationMasterOptions.filter(o => {
            if (o.value === current) return true;
            if (isFiOutros) return allowedFiOutros.includes(o.value);
            if (isCadeiaPesquisa) return allowedCadeia.includes(o.value);
            if (restricted) return allowed.includes(o.value);
            return !allowedCadeia.includes(o.value) && !allowedFiOutros.includes(o.value);
        });
        select.innerHTML = options.map(o => `<option value="${escapeHtml(o.value)}">${escapeHtml(o.text)}</option>`).join('');
        if (current) select.value = current;
    }

    function renderSalsaModalData(analysis) {
        const elLoading = document.getElementById('salsa-modal-loading');
        const elContent = document.getElementById('salsa-modal-content');
        if (elLoading) elLoading.style.display = 'none';
        if (elContent) elContent.style.display = 'flex';

        // Badge
        const badge = document.getElementById('salsa-modal-status-badge');
        if (badge) {
            badge.textContent = `${analysis.level || 'NÍVEL 1'} • ${analysis.status || 'CONCLUÍDO'}`;
            if (analysis.status === 'ERROR') {
                badge.style.background = '#fee2e2';
                badge.style.color = '#dc2626';
            } else if (analysis.status === 'REVISION_REQUIRED' || analysis.requires_human_review) {
                badge.style.background = '#fef3c7';
                badge.style.color = '#d97706';
            } else {
                badge.style.background = '#dcfce7';
                badge.style.color = '#15803d';
            }
        }

        // Classification & Intent
        document.getElementById('salsa-modal-intent').textContent = analysis.intent || '-';
        const justEl = document.getElementById('salsa-modal-justification');
        const ticketDescription = (analysis.extracted_data && analysis.extracted_data.ticket_description) || '';
        // Se a Intenção já inclui a descrição, a linha de baixo mostra a justificação (sem repetir o texto).
        const cleanDescription = ticketDescription.replace(/\s+/g, ' ').trim();
        const descriptionInIntent = cleanDescription && String(analysis.intent || '').includes(cleanDescription.slice(0, 40));
        justEl.textContent = (cleanDescription && !descriptionInIntent ? cleanDescription : analysis.justification) || '-';
        applySalsaClassificationOptions(analysis.classification);
        updateSalsaAgentButtonAppearance(analysis.ticket_key || currentSalsaModalKey, analysis.classification);
        renderSalsaAttachmentCard(analysis);

        // Notice banner semantics
        const noticeText = document.getElementById('salsa-modal-notice-text');
        if (noticeText) {
            if (analysis.requires_human_review || analysis.status === 'REVISION_REQUIRED') {
                noticeText.innerHTML = '<strong>REVISÃO NECESSÁRIA:</strong> Pedido ambíguo, fora dos padrões conhecidos ou dependente de confirmação. Nenhuma operação executada em SAP.';
            } else {
                noticeText.innerHTML = '<strong>CLASSIFICADO (PENDENTE DE PRÉ-VALIDAÇÃO):</strong> Intenção identificada passivamente a partir do texto do Jira. Zero operações executadas em SAP.';
            }
        }

        // Extracted data
        const ext = analysis.extracted_data || {};
        const inputUser = document.getElementById('salsa-modal-input-user');
        const inputHrPernr = document.getElementById('salsa-modal-input-hr-pernr');
        const inputRefUser = document.getElementById('salsa-modal-input-ref-user');
        const elValUser = document.getElementById('salsa-modal-val-user');
        const elValRefUser = document.getElementById('salsa-modal-val-ref-user');
        const elValRequester = document.getElementById('salsa-modal-val-requester');
        const elValEnv = document.getElementById('salsa-modal-val-env');
        const elValOpStatus = document.getElementById('salsa-modal-val-op-status');
        const elValDep = document.getElementById('salsa-modal-val-dependency');

        // Populate editable input fields (preserves value if currently focused by user)
        if (inputUser && document.activeElement !== inputUser) {
            inputUser.value = ext.sap_user_id || '';
        }
        if (inputHrPernr && document.activeElement !== inputHrPernr) {
            inputHrPernr.value = ext.hr_pernr || '';
        }
        if (inputRefUser && document.activeElement !== inputRefUser) {
            inputRefUser.value = ext.reference_user || ext.user_name || '';
        }
        updateSalsaRefUserMark(ext.reference_user || '');

        if (elValUser) elValUser.textContent = ext.sap_user_id || 'Não identificado';
        if (elValRefUser) elValRefUser.textContent = ext.reference_user || (ext.user_name ? `${ext.user_name} (Nome)` : 'Não identificado');
        if (elValRequester) {
            // Nome do solicitante (derivado do e-mail quando o Jira não mostra o nome) e, abaixo, o utilizador SAP.
            const norm = (t) => String(t || '').replace(/\s+/g, ' ').trim().toLowerCase();
            const requesterRaw = String(ext.requester || '').trim();
            const requesterName = requesterRaw.includes('@') ? nameFromSalsaEmail(requesterRaw) : requesterRaw;
            const hrFullName = norm(`${ext.hr_first_name || ''} ${ext.hr_last_name || ''}`);
            const sameHrPerson = Boolean(hrFullName && norm(requesterName) === hrFullName && ext.sap_user_id);
            if (!requesterName) {
                elValRequester.textContent = 'Não identificado';
            } else {
                elValRequester.innerHTML = `<div>${escapeHtml(requesterName)}</div><div id="salsa-requester-sap" style="font-size:0.78rem; color:#64748b; font-weight:600; font-family:monospace; margin-top:2px;"></div>`;
                const sapEl = document.getElementById('salsa-requester-sap');
                if (sameHrPerson) {
                    sapEl.textContent = ext.sap_user_id;
                } else {
                    resolveSalsaRequesterSapUser(currentSalsaModalKey, requesterName, sapEl);
                }
            }
        }

        const hrResult = document.getElementById('salsa-modal-hr-result');
        if (hrResult) {
            const hrItems = [
                ['Nome completo', [ext.hr_first_name, ext.hr_last_name].filter(Boolean).join(' ')],
                ['E-mail', (ext.hr_email || '').toLowerCase()],
                ['Utilizador SAP', ext.sap_user_id],
            ].filter(([, value]) => value);
            hrResult.replaceChildren();
            hrItems.forEach(([label, value]) => {
                const item = document.createElement('div');
                const labelEl = document.createElement('span');
                labelEl.style.cssText = 'display:block; font-size:10px; color:#64748b; font-weight:600;';
                labelEl.textContent = label;
                const valueEl = document.createElement('span');
                valueEl.style.cssText = 'display:flex; align-items:center; height:24px; font-size:11px; font-weight:700; color:#1e293b; word-break:break-all;';
                valueEl.textContent = value;
                if (label === 'Utilizador SAP') {
                    const mark = document.createElement('span');
                    mark.id = 'salsa-sap-user-mark';
                    mark.dataset.username = value;
                    mark.style.cssText = 'margin-left:6px; font-size:13px; font-weight:800;';
                    valueEl.appendChild(mark);
                }
                item.append(labelEl, valueEl);
                hrResult.appendChild(item);
            });
            [
                ['Cargo', 'salsa-modal-input-cargo', 'cargo', ext.cargo],
                ['Departamento', 'salsa-modal-input-departamento', 'departamento', ext.departamento],
            ].forEach(([label, id, field, value]) => {
                const item = document.createElement('div');
                const labelEl = document.createElement('label');
                labelEl.htmlFor = id;
                labelEl.style.cssText = 'display:block; margin-bottom:0; font-size:10px; color:#64748b; font-weight:600;';
                labelEl.textContent = label;
                const input = document.createElement('input');
                input.type = 'text';
                input.id = id;
                input.value = value || '';
                input.placeholder = 'Não identificado';
                input.style.cssText = 'margin-top:0; width:100%; height:24px; box-sizing:border-box; padding:0 6px; font-size:11px; font-weight:700; color:#1e293b; background:#ffffff; border:1px solid #cbd5e1; border-radius:6px; outline:none;';
                input.onfocus = () => { input.style.borderColor = '#6366f1'; };
                input.onchange = () => saveSalsaExtractedField(field, input.value);
                input.onblur = () => saveSalsaExtractedField(field, input.value);
                input.onkeydown = (event) => { if (event.key === 'Enter') input.blur(); };
                item.append(labelEl, input);
                hrResult.appendChild(item);
            });
            hrResult.style.display = 'grid';
            hrResult.style.gridTemplateColumns = 'repeat(5, minmax(0, 1fr))';
            hrResult.style.alignItems = 'start';
            window.applySalsaReadOnlyForClassification(analysis.classification);
            // Os checkboxes de ambiente são preenchidos mais abaixo no render: reaplica depois.
            setTimeout(() => window.applySalsaReadOnlyForClassification(analysis.classification), 0);
            hrResult.style.gap = '8px';
            hrResult.style.color = '#475569';
            if (ext.sap_user_id) updateSalsaSapUserMark(ext.sap_user_id);
        }

        async function runSalsaUserSearch(query, searchType) {
            const started = await fetch('/api/salsa-it-agent/user/search', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                body: JSON.stringify({ query: query, search_type: searchType, system: 'PRD' })
            }).then((r) => (r.ok ? r.json() : null)).catch(() => null);
            if (!started || !started.job_id) return null;
            const deadline = Date.now() + ASI_PFCG_POLL_TIMEOUT_MS;
            while (Date.now() < deadline) {
                await new Promise((resolve) => setTimeout(resolve, ASI_PFCG_POLL_INTERVAL_MS));
                const poll = await fetch(`/api/salsa-it-agent/user/search/${encodeURIComponent(started.job_id)}`, {
                    headers: { 'Accept': 'application/json' }
                }).then((r) => (r.ok ? r.json() : null)).catch(() => null);
                if (!poll) return null;
                if (poll.state === 'pending' || poll.state === 'running') continue;
                if (poll.state !== 'succeeded' || !poll.result) return null;
                return poll.result;
            }
            return null;
        }

        async function checkSalsaSapUserExists(username) {
            const result = await runSalsaUserSearch(username, 'username');
            if (!result || !result.ok) return null;
            const target = username.toUpperCase();
            return result.users.some((u) => String(u.username || '').toUpperCase() === target);
        }

        // Pesquisa a referência por username SAP; se não encontrar, tenta pelo nome.
        async function resolveSalsaReferenceUser(value) {
            // Timeout ou erro na pesquisa conta como "não encontrado" (✗).
            const byUser = (await runSalsaUserSearch(value, 'username')) || { ok: false, users: [] };
            const target = value.toUpperCase();
            const matchUser = byUser.ok ? byUser.users.find((u) => String(u.username || '').toUpperCase() === target) : null;
            if (matchUser) {
                return { state: 'found', username: target, fullName: matchUser.full_name || '' };
            }
            const byName = (await runSalsaUserSearch(value, 'name')) || { ok: false, users: [] };
            if (!byName.ok) return { state: 'none' };
            if (byName.users.length === 1) {
                return { state: 'found', username: byName.users[0].username, fullName: byName.users[0].full_name || '' };
            }
            if (byName.users.length > 1) return { state: 'multiple' };
            return { state: 'none' };
        }

        async function updateSalsaRefUserMark(value) {
            const mark = document.getElementById('salsa-ref-user-mark');
            if (!mark) return;
            mark.dataset.username = value;
            if (!value) {
                mark.textContent = '';
                return;
            }
            mark.textContent = '…';
            mark.style.color = '#64748b';
            mark.title = 'A verificar utilizador de referência...';
            const resolved = await resolveSalsaReferenceUser(value);
            if (mark.dataset.username !== value) return;
            if (resolved.state === 'found') {
                mark.textContent = `✓ ${resolved.username}${resolved.fullName ? ' · ' + resolved.fullName : ''}`;
                mark.style.color = '#15803d';
                mark.title = `Utilizador de referência existe: ${resolved.username}`;
            } else if (resolved.state === 'multiple') {
                mark.textContent = 'Não é possível encontrar';
                mark.style.color = '#dc2626';
                mark.title = 'Mais de um utilizador encontrado pelo nome';
            } else if (resolved.state === 'none') {
                mark.textContent = '✗';
                mark.style.color = '#dc2626';
                mark.title = 'Utilizador de referência não existe';
            } else {
                mark.textContent = '';
            }
        }
        async function updateSalsaSapUserMark(username) {
            const mark = document.getElementById('salsa-sap-user-mark');
            if (!mark) return;
            mark.textContent = '…';
            mark.style.color = '#64748b';
            mark.title = 'A verificar utilizador SAP...';
            const exists = await checkSalsaSapUserExists(username);
            const current = document.getElementById('salsa-sap-user-mark');
            if (!current || current.dataset.username !== username) return;
            if (exists === true) {
                current.textContent = '✓';
                current.style.color = '#15803d';
                current.title = 'Utilizador SAP existe';
                window.applySalsaReadOnlyForClassification(document.getElementById('salsa-modal-classification-code')?.value);
            } else if (exists === false) {
                current.textContent = '✗';
                current.style.color = '#dc2626';
                current.title = 'Utilizador SAP não existe';
                window.applySalsaReadOnlyForClassification(document.getElementById('salsa-modal-classification-code')?.value);
            } else {
                current.textContent = '';
            }
        }


        // Sync environments & checkboxes
        const envList = (ext.sap_environment && Array.isArray(ext.sap_environment)) ? ext.sap_environment : [];
        if (elValEnv) {
            elValEnv.textContent = envList.join(', ');
        }
        const cbPrd = document.getElementById('salsa-env-cb-prd');
        const cbQad = document.getElementById('salsa-env-cb-qad');
        const cbDev = document.getElementById('salsa-env-cb-dev');
        if (cbPrd) cbPrd.checked = envList.includes('PRD');
        if (cbQad) cbQad.checked = envList.includes('QAD');
        if (cbDev) cbDev.checked = envList.includes('DEV');

        if (elValOpStatus) {
            elValOpStatus.textContent = analysis.operational_status || 'READY_FOR_REVIEW';
            if (analysis.operational_status === 'WAITING_FOR_FEEDBACK') {
                elValOpStatus.style.color = '#d97706';
            } else if (analysis.operational_status === 'READY_FOR_REVIEW') {
                elValOpStatus.style.color = '#15803d';
            } else {
                elValOpStatus.style.color = '#dc2626';
            }
        }
        if (elValDep) elValDep.textContent = analysis.identified_dependency || 'Nenhuma dependência impeditiva';

        // Evidences
        const evList = document.getElementById('salsa-modal-evidences-list');
        if (evList) {
            const evs = analysis.evidences || [];
            if (evs.length === 0) {
                evList.innerHTML = '<li>Nenhuma evidência registada</li>';
            } else {
                evList.innerHTML = evs.map(e => `<li>${escapeHtml(e)}</li>`).join('');
            }
        }

        // Missing Info
        const missList = document.getElementById('salsa-modal-missing-list');
        if (missList) {
            const miss = analysis.missing_info || [];
            if (miss.length === 0) {
                missList.innerHTML = '<li style="color:#16a34a;">Nenhuma informação crítica em falta</li>';
            } else {
                missList.innerHTML = miss.map(m => `<li>${escapeHtml(m)}</li>`).join('');
            }
        }

    }

    window.closeAbapDevTicketModal = function() {
        const modal = document.getElementById('abap-dev-ticket-modal');
        if (modal) modal.style.display = 'none';
    };

    window.openAbapDevTicketModal = async function(ticketKey, summary) {
        let modal = document.getElementById('abap-dev-ticket-modal');
        if (!modal) {
            modal = document.createElement('div');
            modal.id = 'abap-dev-ticket-modal';
            modal.style.cssText = 'position:fixed; inset:0; background:rgba(15,23,42,0.55); z-index:9999; display:none; align-items:center; justify-content:center; padding:16px;';
            modal.innerHTML = `
                <div style="background:#ffffff; border-radius:14px; width:100%; max-width:620px; box-shadow:0 20px 50px rgba(15,23,42,0.28); overflow:hidden; display:flex; flex-direction:column;">
                    <div style="display:flex; align-items:center; justify-content:space-between; padding:14px 18px; background:linear-gradient(135deg,#ef4444,#dc2626); color:#ffffff;">
                        <div style="display:flex; align-items:center; gap:8px;">
                            <span style="font-size:16px;">🤖</span>
                            <div>
                                <div style="font-weight:700; font-size:14px;">Criar Ticket em SAP - Desenvolvimento</div>
                                <div id="abap-dev-modal-subtitle" style="font-size:11.5px; opacity:0.9;"></div>
                            </div>
                        </div>
                        <button type="button" onclick="closeAbapDevTicketModal()" style="background:rgba(255,255,255,0.18); border:none; color:#ffffff; width:28px; height:28px; border-radius:8px; cursor:pointer; font-weight:700; font-size:14px;">✕</button>
                    </div>
                    <div style="padding:16px 18px; display:flex; flex-direction:column; gap:12px;">
                        <div style="display:grid; grid-template-columns:1fr 1fr; gap:10px;">
                            <div>
                                <label style="display:block; font-size:11.5px; font-weight:700; color:#475569; margin-bottom:4px;">Tipo de Ticket (Projeto SAP)</label>
                                <select id="abap-dev-modal-issuetype" style="width:100%; padding:7px 10px; border:1px solid #cbd5e1; border-radius:8px; font-size:13px; color:#1e293b; background:#fff;">
                                    <option value="13345" selected>Tarefa</option>
                                    <option value="13347">Épico</option>
                                </select>
                            </div>
                            <div>
                                <label style="display:block; font-size:11.5px; font-weight:700; color:#475569; margin-bottom:4px;">Responsável Desenvolvimento</label>
                                <select id="abap-dev-modal-assignee" style="width:100%; padding:7px 10px; border:1px solid #cbd5e1; border-radius:8px; font-size:13px; color:#1e293b; background:#fff;">
                                    <option value="712020:73648ec7-d178-4a46-9323-f36042ecdc28" selected>Marinho Pereira</option>
                                    <option value="">Não atribuído</option>
                                </select>
                            </div>
                        </div>
                        <div>
                            <label style="display:block; font-size:11.5px; font-weight:700; color:#475569; margin-bottom:4px;">Sumário</label>
                            <input id="abap-dev-modal-summary" type="text" style="width:100%; padding:8px 10px; border:1px solid #cbd5e1; border-radius:8px; font-size:13px; color:#1e293b; box-sizing:border-box;">
                        </div>
                        <div>
                            <label style="display:block; font-size:11.5px; font-weight:700; color:#475569; margin-bottom:4px;">Descrição</label>
                            <textarea id="abap-dev-modal-description" rows="7" style="width:100%; padding:8px 10px; border:1px solid #cbd5e1; border-radius:8px; font-size:12.5px; color:#1e293b; font-family:inherit; resize:vertical; box-sizing:border-box;"></textarea>
                        </div>
                        <div id="abap-dev-modal-feedback" style="display:none; padding:9px 12px; border-radius:8px; font-size:12.5px;"></div>
                    </div>
                    <div style="display:flex; align-items:center; justify-content:flex-end; gap:8px; padding:12px 18px; border-top:1px solid #e2e8f0; background:#f8fafc;">
                        <button type="button" onclick="closeAbapDevTicketModal()" style="padding:7px 14px; border:1px solid #cbd5e1; background:#ffffff; color:#334155; border-radius:8px; font-size:12.5px; font-weight:600; cursor:pointer;">Cancelar</button>
                        <button type="button" id="abap-dev-modal-submit" style="padding:7px 16px; border:none; background:linear-gradient(135deg,#ef4444,#dc2626); color:#ffffff; border-radius:8px; font-size:12.5px; font-weight:700; cursor:pointer;">Criar e Linkar Ticket SAP</button>
                    </div>
                </div>
            `;
            modal.addEventListener('click', (ev) => {
                if (ev.target === modal) window.closeAbapDevTicketModal();
            });
            document.body.appendChild(modal);
        }

        const subEl = document.getElementById('abap-dev-modal-subtitle');
        const sumEl = document.getElementById('abap-dev-modal-summary');
        const descEl = document.getElementById('abap-dev-modal-description');
        const fbEl = document.getElementById('abap-dev-modal-feedback');
        const submitBtn = document.getElementById('abap-dev-modal-submit');
        const issueTypeEl = document.getElementById('abap-dev-modal-issuetype');
        const assigneeEl = document.getElementById('abap-dev-modal-assignee');

        if (subEl) subEl.textContent = `Origem: ${ticketKey} (Project · ABAP · Sem ticket SAP linkado)`;
        if (sumEl) sumEl.value = summary || '';
        if (descEl) descEl.value = `A carregar descrição de ${ticketKey}...`;
        if (fbEl) { fbEl.style.display = 'none'; fbEl.innerHTML = ''; }
        if (submitBtn) {
            submitBtn.disabled = false;
            submitBtn.textContent = 'Criar e Linkar Ticket SAP';
        }
        modal.style.display = 'flex';

        try {
            const resp = await fetch(`/api/jira/tickets/${encodeURIComponent(ticketKey)}/details`);
            const data = await resp.json().catch(() => ({}));
            const rawDesc = String(data.description || '').trim();
            if (descEl) {
                descEl.value = rawDesc
                    ? `Ticket de origem: ${ticketKey}\n\n${rawDesc}`
                    : `Ticket de origem: ${ticketKey}`;
            }
        } catch (e) {
            if (descEl) descEl.value = `Ticket de origem: ${ticketKey}`;
        }

        if (submitBtn) {
            submitBtn.onclick = async () => {
                const cleanSum = String(sumEl ? sumEl.value : '').trim();
                const cleanDesc = String(descEl ? descEl.value : '').trim();
                const issueTypeId = issueTypeEl ? issueTypeEl.value : '13345';
                const assigneeId = assigneeEl ? (assigneeEl.value || null) : null;

                if (!cleanSum) {
                    if (fbEl) {
                        fbEl.style.display = 'block';
                        fbEl.style.background = '#fef2f2';
                        fbEl.style.color = '#b91c1c';
                        fbEl.textContent = 'O sumário é obrigatório.';
                    }
                    return;
                }

                submitBtn.disabled = true;
                submitBtn.textContent = 'A criar no Jira...';
                if (fbEl) { fbEl.style.display = 'none'; }

                try {
                    const res = await fetch(`/api/jira/tickets/${encodeURIComponent(ticketKey)}/create-dev-ticket`, {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                        body: JSON.stringify({
                            summary: cleanSum,
                            description: cleanDesc,
                            issue_type_id: issueTypeId,
                            assignee_account_id: assigneeId
                        })
                    });
                    const payload = await res.json().catch(() => ({}));
                    if (!res.ok || !payload.ok) {
                        throw new Error(payload.detail || payload.message || `Erro HTTP ${res.status}`);
                    }
                    if (fbEl) {
                        fbEl.style.display = 'block';
                        fbEl.style.background = '#ecfdf5';
                        fbEl.style.color = '#047857';
                        fbEl.innerHTML = `✓ Ticket <a href="${escapeHtml(payload.url || '#')}" target="_blank" style="font-weight:700; color:#047857; text-decoration:underline;">${escapeHtml(payload.key || '')}</a> criado em SAP - Desenvolvimento e linkado a <strong>${escapeHtml(ticketKey)}</strong>.`;
                    }
                    submitBtn.textContent = `Criado: ${payload.key || 'OK'}`;
                    if (typeof loadJiraTickets === 'function') {
                        loadJiraTickets(true);
                    }
                } catch (err) {
                    if (fbEl) {
                        fbEl.style.display = 'block';
                        fbEl.style.background = '#fef2f2';
                        fbEl.style.color = '#b91c1c';
                        fbEl.textContent = `Erro ao criar ticket: ${err.message || err}`;
                    }
                    submitBtn.disabled = false;
                    submitBtn.textContent = 'Criar e Linkar Ticket SAP';
                }
            };
        }
    };

    loadJobs().then(() => {
        startPolling();
        switchView('jira');
    });

