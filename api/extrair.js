// POST /api/extrair  — recebe { pdf: "<base64>" } e devolve { success, data | error }
// A chave da Anthropic fica SOMENTE aqui no servidor (variável de ambiente ANTHROPIC_API_KEY).
import Anthropic from "@anthropic-ai/sdk";

const client = new Anthropic(); // lê ANTHROPIC_API_KEY do ambiente
const MODELO = process.env.CLAUDE_MODEL || "claude-haiku-5-5";
const CAMPOS = ["nome", "rg", "cpf", "nome_pai", "nome_mae", "data_nascimento"];

const PROMPT =
  "Extraia do documento SIPEN/SEAP: nome, rg (mantenha o zero no início se houver), " +
  "cpf (o documento tem vários blocos 'CPF informado pelo/pela ...': use o primeiro que tenha um número " +
  "de CPF no formato 000.000.000-00, ignorando os que dizem 'CPF NÃO ENCONTRADO'; só retorne 'Não encontrado' " +
  "se nenhum bloco tiver número), " +
  "nome_pai, nome_mae, data_nascimento (dd/mm/aaaa).\n" +
  "Use a seção 'Dados Certificados pelo SEI' como fonte principal.\n" +
  "Se um campo não existir, deixe-o vazio. Responda SOMENTE com o JSON, sem texto extra:\n" +
  '{"nome":"","rg":"","cpf":"","nome_pai":"","nome_mae":"","data_nascimento":""}';

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ success: false, error: "Use POST." });

  // Senha simples para impedir que qualquer pessoa com o link gaste sua chave
  const senha = process.env.APP_SENHA;
  if (senha && req.headers["x-app-senha"] !== senha) {
    return res.status(401).json({ success: false, error: "Senha incorreta." });
  }

  const pdf = req.body && req.body.pdf;
  if (!pdf || typeof pdf !== "string") return res.status(400).json({ success: false, error: "PDF não enviado." });

  try {
    const msg = await client.messages.create({
      model: MODELO,
      max_tokens: 2048,
      output_config: { effort: "low" },
      messages: [{
        role: "user",
        content: [
          { type: "document", source: { type: "base64", media_type: "application/pdf", data: pdf } },
          { type: "text", text: PROMPT },
        ],
      }],
    });

    if (msg.stop_reason === "refusal") {
      return res.status(200).json({ success: false, error: "O modelo recusou processar este PDF." });
    }

    const texto = msg.content.filter((b) => b.type === "text").map((b) => b.text).join("")
      .replace(/```json|```/g, "").trim();
    const m = texto.match(/\{[\s\S]*\}/);
    if (!m) return res.status(200).json({ success: false, error: "Resposta sem JSON válido." });

    const bruto = JSON.parse(m[0]);
    const data = {};
    for (const k of CAMPOS) data[k] = bruto[k] == null ? "" : String(bruto[k]).trim();
    return res.status(200).json({ success: true, data });
  } catch (e) {
    let erro = e.message || "Erro desconhecido";
    if (e instanceof Anthropic.AuthenticationError) erro = "Chave da Anthropic inválida ou ausente no servidor.";
    else if (e instanceof Anthropic.RateLimitError) erro = "Limite de uso da API atingido. Tente de novo em instantes.";
    else if (e instanceof Anthropic.APIError) erro = "Claude API " + (e.status || "") + ": " + e.message;
    return res.status(200).json({ success: false, error: erro });
  }
}

