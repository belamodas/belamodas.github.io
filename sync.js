
/*
 * Bela Modas | Sincronização do Catálogo
 * Comunicação com Google Apps Script via formulário POST + JSONP.
 */
(() => {
  "use strict";

  const CONFIG = {
    API_URL: "https://script.google.com/macros/s/AKfycbz6AaXYjisiiGS3M7Za_18Dzf2u9bZACZPH_u5njtO_7cXLjuwNe9hBjTI7SydWsesy/exec",
    TIMEOUT: 30000,
    INTERVALO_CONSULTA: 400,
    MAX_FOTO_BYTES: 5 * 1024 * 1024
  };

  const CHAVE_SESSAO_ADMIN = "bela_admin_sessao";
  let tokenAdmin = null;
  let sessaoValidaAte = 0;
  let tokenVendedor = null;
  const CHAVE_NAVEGADOR_ADMIN = "bela_stat_navegador_admin";
  let navegadorAdmin = false;
  function marcarNavegadorAdmin() {
    navegadorAdmin = true;
    try { localStorage.setItem(CHAVE_NAVEGADOR_ADMIN, "1"); } catch (_) {}
  }
  function ignorarEstatisticasAdmin() {
    if (navegadorAdmin || /(?:^|\/)admin\.html\/?$/i.test(location.pathname)) return true;
    try {
      if (localStorage.getItem(CHAVE_NAVEGADOR_ADMIN) === "1") return true;
      const sessao = JSON.parse(localStorage.getItem("bela_admin_sessao") || "null");
      if (sessao?.token && Number(sessao.validadeAte) > Date.now()) {
        marcarNavegadorAdmin();
        return true;
      }
    } catch (_) {}
    if (tokenAdmin && Date.now() < sessaoValidaAte) {
      marcarNavegadorAdmin();
      return true;
    }
    return false;
  }
  function restaurarSessaoAdmin() {
    for (const tipo of ["sessionStorage", "localStorage"]) {
      try {
        const armazenamento = window[tipo];
        const sessao = JSON.parse(armazenamento.getItem(CHAVE_SESSAO_ADMIN) || "null");
        if (sessao?.token && Number(sessao.validadeAte) > Date.now()) {
          tokenAdmin = String(sessao.token);
          sessaoValidaAte = Number(sessao.validadeAte);
          marcarNavegadorAdmin();
          return;
        }
        armazenamento.removeItem(CHAVE_SESSAO_ADMIN);
      } catch (_) {}
    }
  }
  if (/(?:^|\/)admin\.html\/?$/i.test(location.pathname)) restaurarSessaoAdmin();
  try { tokenVendedor = localStorage.getItem("bela_vendedor_token") || null; } catch (_) {}

  function verificarConfiguracao() {
    if (!/^https:\/\/script\.google\.com\/macros\/s\/[^/]+\/exec$/.test(CONFIG.API_URL)) {
      throw new Error("A URL de conexão do Apps Script ainda não foi configurada.");
    }
  }

  function gerarNonce() {
    const bytes = new Uint8Array(24);
    crypto.getRandomValues(bytes);
    return Array.from(bytes, b => b.toString(16).padStart(2, "0")).join("");
  }

  function requisicaoPost(dados) {
    verificarConfiguracao();

    return new Promise((resolve, reject) => {
      const nonce = gerarNonce();
      const iframe = document.createElement("iframe");
      const form = document.createElement("form");
      const nomeIframe = "bela_sync_" + nonce;

      iframe.name = nomeIframe;
      iframe.title = "Conexão do catálogo";
      iframe.style.display = "none";

      form.method = "POST";
      form.action = CONFIG.API_URL;
      form.target = nomeIframe;
      form.style.display = "none";

      Object.entries({ ...dados, nonce }).forEach(([key, value]) => {
        const input = document.createElement("input");
        input.type = "hidden";
        input.name = key;
        input.value = typeof value === "string"
          ? value
          : JSON.stringify(value);
        form.appendChild(input);
      });

      let finished = false;
      let timer;
      let consultaTimer = null;
      let scriptAtual = null;
      let tentativas = 0;

      function limpar() {
        if (consultaTimer) clearTimeout(consultaTimer);
        if (scriptAtual) scriptAtual.remove();
        form.remove();
        iframe.remove();
      }

      function finalizar(error, resultado) {
        if (finished) return;

        finished = true;
        clearTimeout(timer);
        limpar();

        if (error) reject(error);
        else resolve(resultado);
      }

      function consultar() {
        if (finished) return;

        tentativas++;

        const callback = "__belaResposta_" + gerarNonce();
        const script = document.createElement("script");

        scriptAtual = script;

        function limparScript() {
          if (window[callback]) {
            delete window[callback];
          }

          script.remove();

          if (scriptAtual === script) {
            scriptAtual = null;
          }
        }

        window[callback] = resposta => {
          limparScript();

          if (finished) return;

          if (resposta && resposta.pendente === true) {
            consultaTimer = setTimeout(
              consultar,
              CONFIG.INTERVALO_CONSULTA
            );
            return;
          }

          if (!resposta ||
              resposta.nonce !== nonce ||
              typeof resposta.sucesso !== "boolean") {
            finalizar(new Error("Resposta inválida do servidor."));
            return;
          }

          if (!resposta.sucesso) {
            finalizar(new Error(resposta.erro || "Falha na operação."));
            return;
          }

          finalizar(null, resposta.resultado);
        };

        script.onerror = () => {
          limparScript();

          if (!finished) {
            consultaTimer = setTimeout(
              consultar,
              CONFIG.INTERVALO_CONSULTA
            );
          }
        };

        script.src =
          CONFIG.API_URL +
          "?acao=resultado" +
          "&nonce=" + encodeURIComponent(nonce) +
          "&callback=" + encodeURIComponent(callback) +
          "&tentativa=" + tentativas;

        document.head.appendChild(script);
      }

      timer = setTimeout(() => {
        finalizar(new Error("Tempo de conexão esgotado."));
      }, CONFIG.TIMEOUT);

      document.body.append(iframe, form);

      try {
        form.submit();

        // Começa a consultar a resposta sem depender do carregamento do iframe.
        consultaTimer = setTimeout(
          consultar,
          CONFIG.INTERVALO_CONSULTA
        );

      } catch (err) {
        finalizar(new Error("Não foi possível enviar a solicitação."));
      }
    });
  }

  function buscarProdutos() {
    verificarConfiguracao();

    return new Promise((resolve, reject) => {
      const callback = "__belaProdutos_" + gerarNonce();
      const script = document.createElement("script");

      let finished = false;

      const timer = setTimeout(() => {
        finalizar(new Error("Não foi possível carregar os produtos."));
      }, CONFIG.TIMEOUT);

      function finalizar(error, data) {
        if (finished) return;

        finished = true;
        clearTimeout(timer);
        delete window[callback];
        script.remove();

        if (error) {
          reject(error);
        } else if (
          !data ||
          data.sucesso !== true ||
          !Array.isArray(data.produtos)
        ) {
          reject(new Error(
            data?.erro || "Resposta inválida do catálogo."
          ));
        } else {
          resolve(data.produtos);
        }
      }

      window[callback] = data => finalizar(null, data);

      script.onerror = () => {
        finalizar(new Error("Falha ao acessar o catálogo."));
      };

      script.src =
        CONFIG.API_URL +
        "?callback=" + encodeURIComponent(callback) +
        "&tempo=" + Date.now();

      document.head.appendChild(script);
    });
  }

  function buscarEstoqueCatalogo() {
    verificarConfiguracao();
    return new Promise((resolve, reject) => {
      const callback = "__belaEstoque_" + gerarNonce();
      const script = document.createElement("script");
      let finalizado = false;
      const timer = setTimeout(() => terminar(new Error("Consulta de estoque indisponível.")), CONFIG.TIMEOUT);
      function terminar(erro, dados) {
        if (finalizado) return;
        finalizado = true;
        clearTimeout(timer);
        delete window[callback];
        script.remove();
        if (erro) reject(erro);
        else if (!dados || dados.sucesso !== true || !Array.isArray(dados.grupos)) reject(new Error(dados?.erro || "Resposta de estoque inválida."));
        else resolve(dados.grupos);
      }
      window[callback] = dados => terminar(null, dados);
      script.onerror = () => terminar(new Error("Falha ao consultar estoque."));
      script.src = CONFIG.API_URL + "?acao=estoqueCatalogo&callback=" + encodeURIComponent(callback) + "&tempo=" + Date.now();
      document.head.appendChild(script);
    });
  }

  function buscarBanner() {
    verificarConfiguracao();
    return new Promise((resolve, reject) => {
      const callback = "__belaBanner_" + gerarNonce();
      const script = document.createElement("script");
      let finished = false;
      const timer = setTimeout(() => finalizar(new Error("Não foi possível carregar o vídeo do banner.")), CONFIG.TIMEOUT);
      function finalizar(error, data) {
        if (finished) return;
        finished = true;
        clearTimeout(timer);
        delete window[callback];
        script.remove();
        if (error) reject(error);
        else if (!data || data.sucesso !== true) reject(new Error(data?.erro || "Resposta inválida do banner."));
        else resolve(data.banner || {});
      }
      window[callback] = data => finalizar(null, data);
      script.onerror = () => finalizar(new Error("Falha ao consultar o vídeo do banner."));
      script.src = CONFIG.API_URL + "?acao=banner&callback=" + encodeURIComponent(callback) + "&tempo=" + Date.now();
      document.head.appendChild(script);
    });
  }

  function buscarEntregas() {
    verificarConfiguracao();
    return new Promise((resolve, reject) => {
      const callback = "__belaEntregas_" + gerarNonce();
      const script = document.createElement("script");
      let finished = false;
      const timer = setTimeout(() => finalizar(new Error("Não foi possível carregar as configurações de entrega.")), CONFIG.TIMEOUT);
      function finalizar(error, data) {
        if (finished) return;
        finished = true; clearTimeout(timer); delete window[callback]; script.remove();
        if (error) reject(error);
        else if (!data || data.sucesso !== true) reject(new Error(data?.erro || "Resposta inválida das configurações de entrega."));
        else resolve(data.config || {});
      }
      window[callback] = data => finalizar(null, data);
      script.onerror = () => finalizar(new Error("Falha ao consultar as configurações de entrega."));
      script.src = CONFIG.API_URL + "?acao=entregas&callback=" + encodeURIComponent(callback) + "&tempo=" + Date.now();
      document.head.appendChild(script);
    });
  }
  async function calcularEntrega(destino) {
    const endereco = String(destino || "").trim();
    if (!endereco) throw new Error("Informe o endereço completo para calcular a entrega.");
    return requisicaoPost({ acao: "calcularEntrega", destino: endereco });
  }

  async function salvarEntregas(config) {
    exigirSessao();
    return requisicaoPost({ acao: "salvarEntregas", token: tokenAdmin, config });
  }
  async function salvarBanner(videoUrl) {
    exigirSessao();
    return requisicaoPost({
      acao: "salvarBanner",
      token: tokenAdmin,
      video_url: String(videoUrl || "")
    });
  }

  async function entrar(senha, manterConectado = false) {
    if (!senha || senha.length < 12) {
      throw new Error("Informe a senha administrativa.");
    }

    const result = await requisicaoPost({
      acao: "login",
      senha,
      manterConectado
    });

    if (!result?.token || !Number.isFinite(Number(result.validadeSegundos)) || Number(result.validadeSegundos) <= 0) {
      throw new Error("Não foi possível iniciar a sessão.");
    }

    tokenAdmin = result.token;
    sessaoValidaAte = Date.now() + Number(result.validadeSegundos) * 1000;
    marcarNavegadorAdmin();
    const persistir = manterConectado && result.manterConectado === true;
    removerSessaoSalvaAdmin();
    let persistida = false;
    try {
      const armazenamento = persistir ? localStorage : sessionStorage;
      armazenamento.setItem(CHAVE_SESSAO_ADMIN, JSON.stringify({
        token: tokenAdmin,
        validadeAte: sessaoValidaAte
      }));
      persistida = persistir;
    } catch (_) {}

    return { conectado: true, manterConectado: persistida };
  }

  function exigirSessao() {
    if (!tokenAdmin || Date.now() >= sessaoValidaAte) {
      limparSessaoAdmin();
      throw new Error("Sua sessão expirou. Entre novamente.");
    }
  }

  function estaLogado() {
    return Boolean(
      tokenAdmin && Date.now() < sessaoValidaAte
    );
  }

  function removerSessaoSalvaAdmin(token) {
    for (const tipo of ["sessionStorage", "localStorage"]) {
      try {
        const armazenamento = window[tipo];
        const sessao = JSON.parse(armazenamento.getItem(CHAVE_SESSAO_ADMIN) || "null");
        if (!token || sessao?.token === token) armazenamento.removeItem(CHAVE_SESSAO_ADMIN);
      } catch (_) {}
    }
  }

  function limparSessaoAdmin() {
    removerSessaoSalvaAdmin(tokenAdmin);
    tokenAdmin = null;
    sessaoValidaAte = 0;
  }

  async function confirmarSessaoAdmin() {
    if (!estaLogado()) return false;
    const token = tokenAdmin;
    const resultado = await requisicaoPost({ acao: "validarSessaoAdmin", token });
    if (tokenAdmin !== token) return false;
    if (resultado?.valida === false) limparSessaoAdmin();
    return resultado?.valida === true;
  }

  async function sair() {
    const token = tokenAdmin;
    limparSessaoAdmin();
    if (token) await requisicaoPost({ acao: "sair", token });
  }

  async function salvarProduto(produto) {
    exigirSessao();

    return requisicaoPost({
      acao: "salvar",
      token: tokenAdmin,
      produto
    });
  }

  async function excluirProduto(codigo) {
    exigirSessao();

    return requisicaoPost({
      acao: "excluir",
      token: tokenAdmin,
      codigo
    });
  }

  async function salvarOrdemProdutos(codigos) {
    exigirSessao();

    if (!Array.isArray(codigos) || codigos.some(codigo => !String(codigo || "").trim())) {
      throw new Error("A lista de produtos para ordenar é inválida.");
    }

    return requisicaoPost({
      acao: "ordenar",
      token: tokenAdmin,
      codigos: codigos.map(codigo => String(codigo))
    });
  }

  function arquivoBase64(arquivo, tiposPermitidos, limite) {
    return new Promise((resolve, reject) => {
      if (!arquivo || !tiposPermitidos.includes(arquivo.type)) {
        return reject(new Error("Formato de arquivo não permitido."));
      }

      if (arquivo.size > limite) {
        return reject(new Error("O arquivo excede o limite permitido."));
      }

      const reader = new FileReader();

      reader.onload = () => {
        resolve(String(reader.result).split(",")[1]);
      };

      reader.onerror = () => {
        reject(new Error("Não foi possível ler o arquivo."));
      };

      reader.readAsDataURL(arquivo);
    });
  }


  async function cadastrarVendedor(dados) {
    if (!dados || !String(dados.nome || "").trim() || !String(dados.telefone || "").trim() || !String(dados.email || "").trim()) throw new Error("Informe nome, WhatsApp e e-mail para o cadastro.");
    return requisicaoPost({ acao: "cadastrarVendedor", vendedor: {
      nome: String(dados.nome).trim(), telefone: String(dados.telefone).trim(),
      instagram: String(dados.instagram || "").trim(), email: String(dados.email).trim().toLowerCase(),
      senha: String(dados.senha || "")
    }});
  }

  async function entrarVendedor(email, senha) {
    const result = await requisicaoPost({ acao: "loginVendedor", email: String(email || "").trim().toLowerCase(), senha: String(senha || "") });
    if (!result?.token || !Number(result.validadeSegundos)) throw new Error("Não foi possível iniciar a sessão do vendedor.");
    tokenVendedor = result.token;
    try {
      localStorage.setItem("bela_vendedor_token", tokenVendedor);
      localStorage.setItem("bela_vendedor_validade", String(Date.now() + Number(result.validadeSegundos) * 1000));
    } catch (_) {}
    return result;
  }

  function temSessaoVendedor() {
    if (!tokenVendedor) return false;
    try {
      const validade = Number(localStorage.getItem("bela_vendedor_validade") || 0);
      if (validade && Date.now() >= validade) {
        tokenVendedor = null;
        localStorage.removeItem("bela_vendedor_token");
        localStorage.removeItem("bela_vendedor_validade");
        return false;
      }
    } catch (_) {}
    return true;
  }

  function exigirSessaoVendedor() {
    if (!temSessaoVendedor()) throw new Error("Sua sessão expirou. Entre novamente.");
  }

  async function painelVendedor() {
    exigirSessaoVendedor();
    return requisicaoPost({ acao: "painelVendedor", tokenVendedor });
  }
  async function salvarChavePixVendedor(chavePix){exigirSessaoVendedor();return requisicaoPost({acao:"salvarChavePixVendedor",tokenVendedor,chavePix:String(chavePix||"")});}

  async function trocarSenhaVendedor(novaSenha) {
    exigirSessaoVendedor();
    return requisicaoPost({ acao: "trocarSenhaVendedor", tokenVendedor, novaSenha: String(novaSenha || "") });
  }

  async function sairVendedor() {
    if (tokenVendedor) { try { await requisicaoPost({ acao: "sairVendedor", tokenVendedor }); } catch (_) {} }
    tokenVendedor = null;
    try {
      localStorage.removeItem("bela_vendedor_token");
      localStorage.removeItem("bela_vendedor_validade");
    } catch (_) {}
  }

  async function registrarPedidoVendedor(pedido) {
    return requisicaoPost({ acao: "registrarPedidoVendedor", pedido });
  }
  async function estatisticasCatalogo(dias) {
    exigirSessao();
    return requisicaoPost({acao:"estatisticasCatalogo",token:tokenAdmin,dias:String(dias)});
  }
  // Eventos anonimizados, em lotes e sem bloquear navegação ou compra.
  const filaEstatisticas=[];
  const idEstatistica=()=>gerarNonce();
  function idLocalEstatistica(storage,chave) {
    try {let id=storage.getItem(chave);if(!id){id=idEstatistica();storage.setItem(chave,id);}return id;}catch(_){return idEstatistica();}
  }
  let visitanteEstatistica="",sessaoEstatistica="",timerEstatistica;
  function enviarEstatisticas() {
    clearTimeout(timerEstatistica);
    if(ignorarEstatisticasAdmin()){filaEstatisticas.length=0;return;}
    if(!filaEstatisticas.length)return;
    const lote=filaEstatisticas.splice(0,15);
    const dados=new URLSearchParams({acao:"registrarEstatisticas",nonce:gerarNonce(),eventos:JSON.stringify(lote)});
    // Sem confirmação de entrega: métricas aproximadas, não dados financeiros.
    try {
      if(!navigator.sendBeacon || !navigator.sendBeacon(CONFIG.API_URL,dados)){
        fetch(CONFIG.API_URL,{method:"POST",mode:"no-cors",body:dados,keepalive:true}).catch(()=>{});
      }
    }catch(_){}
    if(filaEstatisticas.length)timerEstatistica=setTimeout(enviarEstatisticas,100);
  }
  function registrarEventoCatalogo(evento,dados={}) {
    try {
      if(ignorarEstatisticasAdmin())return;
      if(!visitanteEstatistica){try{visitanteEstatistica=idLocalEstatistica(localStorage,"bela_stat_visitante");}catch(_){visitanteEstatistica=idEstatistica();}}
      if(!sessaoEstatistica){try{sessaoEstatistica=idLocalEstatistica(sessionStorage,"bela_stat_sessao");}catch(_){sessaoEstatistica=idEstatistica();}}
      filaEstatisticas.push({id:idEstatistica(),sessao:sessaoEstatistica,visitante:visitanteEstatistica,evento,origem:dados.origem||"direto",vendedor:dados.vendedor||"",produto:dados.produto||"",categoria:dados.categoria||""});
      clearTimeout(timerEstatistica);
      if(filaEstatisticas.length>=15)enviarEstatisticas();else timerEstatistica=setTimeout(enviarEstatisticas,2500);
    }catch(_){}
  }
  window.addEventListener("pagehide",enviarEstatisticas);
  document.addEventListener("visibilitychange",()=>{if(document.hidden)enviarEstatisticas();});

  async function validarCupom(pedido) {
    return requisicaoPost({ acao: "validarCupom", pedido });
  }
  async function finalizarCheckout(pedido) {
    return requisicaoPost({ acao: "finalizarCheckout", pedido });
  }
  async function listarCupons() {
    exigirSessao();
    const r=await requisicaoPost({acao:"listarCupons",token:tokenAdmin});
    return Array.isArray(r)?r:[];
  }
  async function salvarCupom(cupom) {
    exigirSessao();
    return requisicaoPost({acao:"salvarCupom",token:tokenAdmin,cupom});
  }
  async function alternarCupom(codigo,ativo) {
    exigirSessao();
    return requisicaoPost({acao:"alternarCupom",token:tokenAdmin,codigo,ativo:String(Boolean(ativo))});
  }

  async function resetarSenhaVendedor(id) {
    exigirSessao();
    return requisicaoPost({ acao: "resetarSenhaVendedor", token: tokenAdmin, id });
  }

  async function listarPedidosVendedores() {
    exigirSessao();
    const resultado = await requisicaoPost({ acao: "listarPedidosVendedores", token: tokenAdmin });
    return Array.isArray(resultado) ? resultado : [];
  }

  async function listarTodosPedidos() {
    exigirSessao();
    const resultado = await requisicaoPost({ acao: "listarTodosPedidos", token: tokenAdmin });
    if (!Array.isArray(resultado)) throw new Error("A consulta unificada de pedidos não retornou uma lista.");
    return resultado;
  }

  async function atualizarPedidoLoja(id, status, motivoCancelamento = "") {
    exigirSessao();
    return requisicaoPost({ acao: "atualizarPedidoLoja", token: tokenAdmin, id, status, motivoCancelamento });
  }

  async function excluirPedidoAdmin(id, origem) {
    exigirSessao();
    if (!id || !["loja", "vendedor"].includes(origem)) throw new Error("Selecione o pedido e sua origem.");
    return requisicaoPost({ acao: "excluirPedidoAdmin", token: tokenAdmin, id, origem });
  }

  async function atualizarPedidoVendedor(id, status, motivoCancelamento = "") {
    exigirSessao();
    return requisicaoPost({ acao: "atualizarPedidoVendedor", token: tokenAdmin, id, status, motivoCancelamento });
  }
  async function listarPagamentosVendedores(){exigirSessao();return requisicaoPost({acao:"listarPagamentosVendedores",token:tokenAdmin});}
  async function registrarPagamentoVendedor(dados,arquivo){exigirSessao();const base64=await arquivoBase64(arquivo,["application/pdf","image/jpeg","image/png"],3*1024*1024);return requisicaoPost({acao:"registrarPagamentoVendedor",token:tokenAdmin,pagamento:{...dados,nomeArquivo:arquivo.name,tipo:arquivo.type,base64}});}

  async function listarVendedores() {
    exigirSessao();
    const resultado = await requisicaoPost({ acao: "listarVendedores", token: tokenAdmin });
    return Array.isArray(resultado) ? resultado : (resultado?.vendedores || []);
  }

  async function atualizarVendedor(id, status, comissao) {
    exigirSessao();
    if (!id || (status && !["pendente","aprovado","reprovado","bloqueado"].includes(status))) throw new Error("Dados de atualização do vendedor inválidos.");
    const dados = { acao: "atualizarVendedor", token: tokenAdmin, id, status: status || "" };
    if (comissao !== undefined) dados.comissao = Number(comissao);
    return requisicaoPost(dados);
  }

  async function excluirVendedor(id) {
    exigirSessao();
    if (!id) throw new Error("Vendedor não informado.");
    return requisicaoPost({ acao: "excluirVendedor", token: tokenAdmin, id });
  }

  async function enviarArquivo(codigo, arquivo, tipoMidia) {
    exigirSessao();

    const imagem = tipoMidia === "foto";

    const tipos = imagem
      ? ["image/jpeg", "image/png", "image/webp", "image/gif"]
      : ["video/mp4", "video/webm"];

    const limite = imagem
      ? CONFIG.MAX_FOTO_BYTES
      : 8 * 1024 * 1024;

    const base64 = await arquivoBase64(
      arquivo,
      tipos,
      limite
    );

    return requisicaoPost({
      acao: "midia",
      token: tokenAdmin,
      codigo,
      tipoMidia,
      nomeArquivo: arquivo.name,
      tipo: arquivo.type,
      base64
    });
  }

  async function enviarFoto(codigo, arquivo) {
    return enviarArquivo(codigo, arquivo, "foto");
  }

  async function enviarVideo(codigo, arquivo) {
    return enviarArquivo(codigo, arquivo, "video");
  }

  window.BelaSync = Object.freeze({
    buscarProdutos,
    buscarEstoqueCatalogo,
    buscarBanner,
    salvarBanner,
    entrar,
    sair,
    estaLogado,
    confirmarSessaoAdmin,
    salvarProduto,
    excluirProduto,
    salvarOrdemProdutos,
    cadastrarVendedor,
    entrarVendedor,
    temSessaoVendedor,
    painelVendedor,
    salvarChavePixVendedor,
    trocarSenhaVendedor,
    sairVendedor,
    registrarPedidoVendedor,
    estatisticasCatalogo,
    registrarEventoCatalogo,
    validarCupom,
    finalizarCheckout,
    listarCupons,
    salvarCupom,
    alternarCupom,
    resetarSenhaVendedor,
    listarPedidosVendedores,
    listarTodosPedidos,
    atualizarPedidoLoja,
    excluirPedidoAdmin,
    atualizarPedidoVendedor,
    listarPagamentosVendedores,
    registrarPagamentoVendedor,
    listarVendedores,
    atualizarVendedor,
    excluirVendedor,
    buscarEntregas,
    calcularEntrega,
    salvarEntregas,
    enviarFoto,
    enviarVideo
  });

})();
