import { GoogleGenAI } from "@google/genai";

export async function getFleetInsights(anomalies: any[], stats: any, topBottom?: any, customApiKey?: string) {
  const apiKey = customApiKey || process.env.GEMINI_API_KEY;

  if (!apiKey) {
    throw new Error("Chave de API do Gemini não configurada. Por favor, configure-a nas configurações ou como variável de ambiente (GEMINI_API_KEY).");
  }

  const ai = new GoogleGenAI({ apiKey });
  
  const prompt = `
    Você é um analista de frota sênior e especialista em logística e eficiência energética.
    Analise os seguintes dados da frota e forneça um relatório executivo estratégico em português (Brasil).

    Estatísticas Gerais do Período:
    - KM Total Percorrido: ${stats.totalKm.toLocaleString('pt-BR', { maximumFractionDigits: 0 })} km
    - KM Produtivo (Informado): ${stats.totalKmProdutivo.toLocaleString('pt-BR', { maximumFractionDigits: 0 })} km
    - Consumo Total: ${stats.totalLitros.toLocaleString('pt-BR', { maximumFractionDigits: 0 })} litros
    - Eficiência Média (KM/L): ${stats.avgKml.toFixed(2)} km/l
    - Custo Total com Combustível: R$ ${stats.totalValor.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}
    - Custo por KM: R$ ${(stats.totalValor / (stats.totalKm || 1)).toFixed(2)} / km

    ${topBottom ? `
    Destaques de Performance:
    - Melhores Médias: ${topBottom.top3.map((v: any) => `${v.name} (${v.kml.toFixed(2)} km/l)`).join(', ')}
    - Piores Médias: ${topBottom.bottom3.map((v: any) => `${v.name} (${v.kml.toFixed(2)} km/l)`).join(', ')}
    - Maior Custo: ${topBottom.highestCost?.name} (R$ ${topBottom.highestCost?.valor.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })})
    ` : ''}

    Anomalias e Alertas Críticos (${anomalies.length} totais):
    ${anomalies.slice(0, 15).map(a => `- ${a.PLACA} (${a.DATA}): ${a.reason} [KM: ${a.DISTANCE}, L: ${a.LITROS}, KML: ${a.KML?.toFixed(2)}]`).join('\n')}
    ${anomalies.length > 15 ? `... e mais ${anomalies.length - 15} outras anomalias que requerem atenção.` : ''}

    Seu relatório deve conter:
    1. **Sumário Executivo**: Uma frase impactante sobre a saúde da frota.
    2. **Análise de Eficiência**: Comentário sobre a média de ${stats.avgKml.toFixed(2)} km/l e o custo por KM.
    3. **Pontos de Atenção**: Destaque as anomalias mais graves (ex: consumos impossíveis ou falta de dados).
    4. **Plano de Ação**: 3 a 5 recomendações práticas para reduzir custos e melhorar a coleta de dados.

    Use Markdown para formatação, com títulos claros e emojis para facilitar a leitura.
  `;

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3-flash-preview",
      contents: [{ parts: [{ text: prompt }] }],
    });

    return response.text || "Não foi possível gerar insights no momento.";
  } catch (error) {
    console.error("Error generating insights:", error);
    return "Erro ao conectar com a inteligência artificial. Verifique sua chave de API.";
  }
}
