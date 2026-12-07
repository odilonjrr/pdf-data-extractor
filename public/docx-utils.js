// Geração e mescla de .docx no navegador (sem Google Drive).
// Funciona no navegador (usa window.PizZip / window.docxtemplater) e no Node (para testes).
(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory(require("pizzip"), require("docxtemplater"));
  } else {
    root.DocxUtils = factory(root.PizZip, root.docxtemplater);
  }
})(typeof self !== "undefined" ? self : this, function (PizZip, Docxtemplater) {
  "use strict";

  var DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

  function escXml(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function gerarBlob(zip) {
    return zip.generate({ type: "uint8array", compression: "DEFLATE", mimeType: DOCX_MIME });
  }

  // ---------- 1. Declaração: preenche {NOME}, {RG}, {CPF}, {NOME_PAI}, {NOME_MAE}, {DATA_NASCIMENTO} ----------

  function mapaCampos(d) {
    return {
      NOME: d.nome || "", RG: d.rg || "", CPF: d.cpf || "", NOME_PAI: d.nome_pai || "",
      NOME_MAE: d.nome_mae || "", DATA_NASCIMENTO: d.data_nascimento || ""
    };
  }

  // Plano B: troca marcador por marcador mesmo que o Word tenha partido o texto em vários pedaços.
  function substituirManual(zip, mapa) {
    var partes = Object.keys(zip.files).filter(function (n) {
      return /^word\/(document|header\d*|footer\d*)\.xml$/.test(n);
    });
    partes.forEach(function (nome) {
      var xml = zip.file(nome).asText();
      xml = xml.replace(/<w:p[ >][\s\S]*?<\/w:p>/g, function (par) {
        var tRe = /(<w:t(?: [^>]*)?>)([\s\S]*?)(<\/w:t>)/g, pedacos = [], m;
        while ((m = tRe.exec(par))) pedacos.push(m[2]);
        var texto = pedacos.join("");
        if (texto.indexOf("{") < 0) return par;
        var novo = texto;
        Object.keys(mapa).forEach(function (k) {
          novo = novo.split("{" + k + "}").join(escXml(mapa[k]));
        });
        novo = novo.split("{NOME_MAE)").join(escXml(mapa.NOME_MAE)); // erro de digitação do modelo antigo
        if (novo === texto) return par;
        var i = 0;
        return par.replace(tRe, function (_, ab, __, fe) {
          var conteudo = i++ === 0 ? novo : "";
          return ab.replace(/^<w:t(?![^>]*xml:space)/, '<w:t xml:space="preserve"') + conteudo + fe;
        });
      });
      zip.file(nome, xml);
    });
    return zip;
  }

  function preencherDeclaracao(modeloBytes, dados) {
    var mapa = mapaCampos(dados);
    try {
      var doc = new Docxtemplater(new PizZip(modeloBytes), {
        paragraphLoop: true, linebreaks: true, nullGetter: function () { return ""; },
        errorLogger: function () {}
      });
      doc.render(mapa);
      return gerarBlob(doc.getZip());
    } catch (e) {
      // Modelo com marcador malformado (ex.: "{NOME_MAE)"): usa a troca manual.
      return gerarBlob(substituirManual(new PizZip(modeloBytes), mapa));
    }
  }

  // ---------- 2. CI para o SEI (documento criado do zero, Arial 12) ----------

  function paragrafo(texto, depois) {
    return '<w:p><w:pPr><w:spacing w:after="' + depois + '"/><w:jc w:val="both"/></w:pPr>' +
      '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>' +
      '<w:t xml:space="preserve">' + escXml(texto) + "</w:t></w:r></w:p>";
  }

  function gerarCIDocx(dataEvento, lista) {
    var intro = "Srº Diretor, Cumprimentando-o, tem o presente o objetivo de informar o " +
      "comparecimento do Projeto Identificando Cidadão em " + dataEvento +
      ", a partir das 09:00Hs, para efetuar a confecção das identidades dos " +
      "internos(as) abaixo relacionados(as):";
    var corpo = paragrafo(intro, 240);
    lista.forEach(function (it, i) {
      corpo += paragrafo((i + 1) + ".      " + (it.nome || "") + ", RG: " + (it.rg || ""), 40);
    });
    var zip = new PizZip();
    zip.file("[Content_Types].xml",
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      "</Types>");
    zip.file("_rels/.rels",
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      "</Relationships>");
    zip.file("word/document.xml",
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>' + corpo +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1701" w:bottom="1417" w:left="1701" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>' +
      "</w:body></w:document>");
    return gerarBlob(zip);
  }

  // ---------- 3. Mesclar vários .docx (um após o outro, com quebra de página) ----------

  var REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
  var PAGE_BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';

  function lerRels(xml) {
    var out = [], re = /<Relationship\b([^>]*?)\/?>/g, m;
    while ((m = re.exec(xml || ""))) {
      var a = m[1], g = function (n) { var r = new RegExp(n + '="([^"]*)"').exec(a); return r ? r[1] : null; };
      out.push({ id: g("Id"), type: g("Type"), target: g("Target"), mode: g("TargetMode") });
    }
    return out;
  }
  function relXml(r) {
    return '<Relationship Id="' + r.id + '" Type="' + r.type + '" Target="' + escXml(r.target) + '"' +
      (r.mode ? ' TargetMode="' + r.mode + '"' : "") + "/>";
  }
  function corpoDe(xml) {
    var ini = xml.indexOf(">", xml.indexOf("<w:body")) + 1, fim = xml.lastIndexOf("</w:body>");
    var corpo = xml.slice(ini, fim);
    var s = corpo.lastIndexOf("<w:sectPr");
    var finalSect = "";
    if (s >= 0 && corpo.indexOf("</w:p>", s) < 0 && corpo.indexOf("</w:tbl>", s) < 0) {
      finalSect = corpo.slice(s); corpo = corpo.slice(0, s);
    }
    return { corpo: corpo, sect: finalSect, ini: ini, fim: fim };
  }
  // Garante que o documento final declare todos os prefixos XML (wp:, a:, pic:...) usados pelos outros.
  function juntarNamespaces(destino, origem) {
    var raizO = /<w:document\b[^>]*>/.exec(origem), raizD = /<w:document\b[^>]*>/.exec(destino);
    if (!raizO || !raizD) return destino;
    var novos = "", re = /\sxmlns:([\w]+)="([^"]*)"/g, m;
    while ((m = re.exec(raizO[0]))) {
      if (raizD[0].indexOf("xmlns:" + m[1] + "=") < 0 && novos.indexOf("xmlns:" + m[1] + "=") < 0) novos += " xmlns:" + m[1] + '="' + m[2] + '"';
    }
    if (!novos) return destino;
    var nova = raizD[0].replace(/^<w:document/, "<w:document" + novos);
    return destino.replace(raizD[0], nova);
  }
  function extensao(nome) { var m = /\.([^.\/]+)$/.exec(nome); return m ? m[1].toLowerCase() : ""; }
  function caminhoWord(target) { return target.indexOf("/") === 0 ? target.slice(1) : "word/" + target.replace(/^\.\//, ""); }

  function mesclarDocx(listaBytes) {
    if (!listaBytes || listaBytes.length < 2) throw new Error("Selecione pelo menos 2 arquivos .docx.");
    var master = new PizZip(listaBytes[0]);
    var docXml = master.file("word/document.xml").asText();
    var relsNome = "word/_rels/document.xml.rels";
    var relsXml = master.file(relsNome) ? master.file(relsNome).asText()
      : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    var ctXml = master.file("[Content_Types].xml").asText();
    var base = corpoDe(docXml);
    var corpoFinal = base.corpo;
    var sectAnterior = base.sect;
    var novosRels = "";

    // Fecha a seção do documento anterior: uma quebra de seção "próxima página" (ou quebra de página simples).
    function fecharSecao(sect) {
      if (!sect) return PAGE_BREAK;
      return "<w:p><w:pPr>" + sect.replace(/<w:type\b[^>]*\/>/g, "") + "</w:pPr></w:p>";
    }

    function garantirDefault(ext, ctOrigem) {
      if (!ext || new RegExp('Extension="' + ext + '"', "i").test(ctXml)) return;
      var m = new RegExp('<Default Extension="' + ext + '" ContentType="([^"]*)"', "i").exec(ctOrigem);
      var tipo = m ? m[1] : (ext === "png" ? "image/png" : ext === "jpg" || ext === "jpeg" ? "image/jpeg" : "application/octet-stream");
      ctXml = ctXml.replace("</Types>", '<Default Extension="' + ext + '" ContentType="' + tipo + '"/></Types>');
    }

    for (var i = 1; i < listaBytes.length; i++) {
      var z = new PizZip(listaBytes[i]);
      var ctOrig = z.file("[Content_Types].xml").asText();
      var xmlOrigem = z.file("word/document.xml").asText();
      docXml = juntarNamespaces(docXml, xmlOrigem);
      var parte = corpoDe(xmlOrigem);
      var corpo = parte.corpo;
      var rels = lerRels(z.file(relsNome) ? z.file(relsNome).asText() : "");
      var prefixo = "m" + i + "_";
      var mapaId = {};

      rels.forEach(function (r) {
        var tipo = (r.type || "").replace(REL, "");
        var novoId = "rIdM" + i + "x" + r.id;
        if (tipo === "hyperlink") {
          mapaId[r.id] = novoId; novosRels += relXml({ id: novoId, type: r.type, target: r.target, mode: r.mode });
        } else if (tipo === "image" && r.mode !== "External") {
          var origem = caminhoWord(r.target), arq = z.file(origem);
          if (!arq) return;
          var destino = "media/" + prefixo + origem.split("/").pop();
          master.file("word/" + destino, arq.asUint8Array());
          garantirDefault(extensao(destino), ctOrig);
          mapaId[r.id] = novoId; novosRels += relXml({ id: novoId, type: r.type, target: destino });
        } else if (tipo === "header" || tipo === "footer") {
          var p = caminhoWord(r.target), xp = z.file(p);
          if (!xp) return;
          var nomeArq = p.split("/").pop(), novoNome = prefixo + nomeArq;
          var conteudo = xp.asText();
          // rels do cabeçalho/rodapé (imagens, ex.: brasão)
          var hr = z.file("word/_rels/" + nomeArq + ".rels");
          if (hr) {
            var hrels = lerRels(hr.asText()), saida = "";
            hrels.forEach(function (h) {
              if (/\/image$/.test(h.type) && h.mode !== "External") {
                var o = caminhoWord(h.target), f = z.file(o);
                if (!f) return;
                var d = "media/" + prefixo + o.split("/").pop();
                master.file("word/" + d, f.asUint8Array());
                garantirDefault(extensao(d), ctOrig);
                saida += relXml({ id: h.id, type: h.type, target: d });
              } else { saida += relXml(h); }
            });
            master.file("word/_rels/" + novoNome + ".rels",
              '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + saida + "</Relationships>");
          }
          master.file("word/" + novoNome, conteudo);
          var ov = new RegExp('<Override PartName="/word/' + nomeArq.replace(".", "\\.") + '" ContentType="([^"]*)"').exec(ctOrig);
          ctXml = ctXml.replace("</Types>", '<Override PartName="/word/' + novoNome + '" ContentType="' +
            (ov ? ov[1] : "application/vnd.openxmlformats-officedocument.wordprocessingml." + tipo + "+xml") + '"/></Types>');
          mapaId[r.id] = novoId; novosRels += relXml({ id: novoId, type: r.type, target: novoNome });
        }
      });

      corpo = corpo.replace(/(r:(?:id|embed|link))="([^"]+)"/g, function (all, attr, id) {
        return mapaId[id] ? attr + '="' + mapaId[id] + '"' : all;
      });
      // Cada documento mantém a própria seção (margens, cabeçalho e rodapé).
      var sect = parte.sect.replace(/(r:id)="([^"]+)"/g, function (all, attr, id) {
        return mapaId[id] ? attr + '="' + mapaId[id] + '"' : all;
      });
      corpoFinal += fecharSecao(sectAnterior) + corpo;
      sectAnterior = sect;
    }

    // IDs de desenho únicos (evita aviso de "conteúdo ilegível" no Word)
    var n = 1;
    corpoFinal = corpoFinal.replace(/(<wp:docPr\b[^>]*?\bid=")(\d+)(")/g, function (_, a, __, c) { return a + (1000 + n++) + c; });

    var fim = corpoDe(docXml); // posições recalculadas (a raiz pode ter ganho namespaces)
    docXml = docXml.slice(0, fim.ini) + corpoFinal + sectAnterior + docXml.slice(fim.fim);
    relsXml = relsXml.replace("</Relationships>", novosRels + "</Relationships>");
    master.file("word/document.xml", docXml);
    master.file(relsNome, relsXml);
    master.file("[Content_Types].xml", ctXml);
    return gerarBlob(master);
  }

  return {
    DOCX_MIME: DOCX_MIME,
    preencherDeclaracao: preencherDeclaracao,
    gerarCIDocx: gerarCIDocx,
    mesclarDocx: mesclarDocx
  };
});
