"use client";

import React, { useState, useRef } from "react";
import {
  UploadCloud,
  FileText,
  CheckCircle2,
  AlertCircle,
  Download,
  RefreshCw,
  FileSpreadsheet,
  Sparkles,
  Trash2,
  HelpCircle,
  ChevronDown,
  ChevronUp
} from "lucide-react";
import { processTemplate, ProcessedTemplate } from "../utils/documentProcessor";
import * as XLSX from "xlsx";

export default function Home() {
  // Estados para Upload e Processamento
  const [file, setFile] = useState<File | null>(null);
  const [template, setTemplate] = useState<ProcessedTemplate | null>(null);
  const [formData, setFormData] = useState<Record<string, string>>({});
  
  // Estados de UI
  const [isDragging, setIsDragging] = useState(false);
  const [isParsing, setIsParsing] = useState(false);
  const [isGenerating, setIsGenerating] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [success, setSuccess] = useState(false);
  const [showHelpId, setShowHelpId] = useState<number | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);

  // Auxiliar para baixar arquivos (Blob) no navegador
  const downloadBlob = (blob: Blob, filename: string) => {
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    window.URL.revokeObjectURL(url);
  };

  // Geradores de Modelos de Teste locais
  const downloadSampleTxt = () => {
    const text = `Contrato de Prestação de Serviços\n\nContratante: {{nome_contratante}}\nCPF/CNPJ: {{documento_contratante}}\n\nContratado: {{nome_contratado}}\nServiço a ser realizado: {{descricao_servico}}\nValor acordado: R$ {{valor_servico}}\n\nCidade de assinatura: {{cidade}}, em {{data_assinatura}}.\n\n___________________________________\nAssinatura do Contratante`;
    const blob = new Blob([text], { type: "text/plain;charset=utf-8" });
    downloadBlob(blob, "modelo_servico.txt");
  };

  const downloadSampleXlsx = () => {
    const wb = XLSX.utils.book_new();
    const wsData = [
      ["Recibo de Pagamento"],
      ["", ""],
      ["Recebemos de:", "{{nome_pagador}}"],
      ["A quantia de:", "R$ {{valor_recebido}}"],
      ["Referente a:", "{{referencia_pagamento}}"],
      ["", ""],
      ["Data de Emissão:", "{{data_emissao}}"],
      ["Responsável:", "{{nome_emissor}}"]
    ];
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    XLSX.utils.book_append_sheet(wb, ws, "Recibo");
    const outArray = XLSX.write(wb, { type: "array", bookType: "xlsx" });
    const blob = new Blob([outArray], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    downloadBlob(blob, "modelo_recibo.xlsx");
  };

  // Processa o arquivo selecionado
  const handleFileChange = async (selectedFile: File) => {
    setError(null);
    setSuccess(false);
    setIsParsing(true);
    setTemplate(null);
    setFile(selectedFile);

    try {
      const processed = await processTemplate(selectedFile);
      setTemplate(processed);
      
      // Inicializa o formulário com campos vazios
      const initialForm: Record<string, string> = {};
      processed.tags.forEach(tag => {
        initialForm[tag] = "";
      });
      setFormData(initialForm);
    } catch (err: any) {
      console.error(err);
      setError(err.message || "Erro desconhecido ao processar o arquivo.");
      setFile(null);
    } finally {
      setIsParsing(false);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFileChange(e.dataTransfer.files[0]);
    }
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = () => {
    setIsDragging(false);
  };

  const triggerFileInput = () => {
    fileInputRef.current?.click();
  };

  // Preenche dados fictícios inteligentes para testes rápidos
  const handlePreFillMockData = () => {
    if (!template) return;
    
    const today = new Date().toLocaleDateString("pt-BR");
    const mockData: Record<string, string> = {};

    template.tags.forEach(tag => {
      const lower = tag.toLowerCase();
      if (lower.includes("nome") || lower.includes("contratante") || lower.includes("contratado") || lower.includes("pagador") || lower.includes("emissor")) {
        if (lower.includes("contratante")) mockData[tag] = "Roberto Santos";
        else if (lower.includes("contratado")) mockData[tag] = "Ana Silva Consultoria Ltda";
        else if (lower.includes("pagador")) mockData[tag] = "Carlos Eduardo";
        else if (lower.includes("emissor") || lower.includes("assinatura")) mockData[tag] = "Fernanda Ramos";
        else mockData[tag] = "José de Alencar";
      } else if (lower.includes("data") || lower.includes("emissao") || lower.includes("assinatura")) {
        mockData[tag] = today;
      } else if (lower.includes("valor") || lower.includes("servico") || lower.includes("recebido")) {
        mockData[tag] = "1.500,00";
      } else if (lower.includes("documento") || lower.includes("cpf") || lower.includes("cnpj")) {
        mockData[tag] = lower.includes("cnpj") ? "12.345.678/0001-90" : "123.456.789-00";
      } else if (lower.includes("cidade")) {
        mockData[tag] = "São Paulo";
      } else if (lower.includes("descricao") || lower.includes("referencia")) {
        mockData[tag] = lower.includes("servico") ? "Desenvolvimento de Website Institucional" : "Consultoria de TI";
      } else {
        // Fallback: Capitaliza o nome da tag
        mockData[tag] = tag.charAt(0).toUpperCase() + tag.slice(1).replace(/_/g, " ");
      }
    });

    setFormData(mockData);
    setSuccess(false);
  };

  // Limpa o estado atual e permite subir outro arquivo
  const handleReset = () => {
    setFile(null);
    setTemplate(null);
    setFormData({});
    setSuccess(false);
    setError(null);
  };

  // Trata a submissão e geração do arquivo final
  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!template || !file) return;

    setIsGenerating(true);
    setSuccess(false);
    setError(null);

    try {
      const outputBlob = await template.generate(formData);
      
      // Adiciona o sufixo "-preenchido" ao nome do arquivo
      const nameParts = file.name.split(".");
      const ext = nameParts.pop();
      const baseName = nameParts.join(".");
      const newFilename = `${baseName}-preenchido.${ext}`;

      downloadBlob(outputBlob, newFilename);
      setSuccess(true);
    } catch (err: any) {
      console.error(err);
      setError("Falha ao gerar o documento final. Verifique os dados inseridos.");
    } finally {
      setIsGenerating(false);
    }
  };

  // Accordion FAQ/Ajuda
  const toggleHelp = (id: number) => {
    setShowHelpId(showHelpId === id ? null : id);
  };

  return (
    <div className="min-h-screen bg-[#fafafa] text-[#1f2937] antialiased flex flex-col font-sans transition-colors duration-200">
      
      {/* Header Minimalista */}
      <header className="border-b border-[#e5e7eb] bg-white sticky top-0 z-40">
        <div className="max-w-4xl mx-auto px-6 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="bg-blue-600 text-white p-2 rounded-lg flex items-center justify-center shadow-sm">
              <Sparkles size={18} className="animate-pulse" />
            </div>
            <div>
              <span className="font-bold text-lg tracking-tight text-gray-900">PreencheFácil</span>
              <span className="text-xs text-gray-500 block -mt-1 font-medium">Marcadores de Documentos</span>
            </div>
          </div>
          <div className="flex items-center gap-4">
            <a
              href="https://github.com"
              target="_blank"
              rel="noopener noreferrer"
              className="text-gray-500 hover:text-gray-900 transition-colors flex items-center gap-1.5 text-sm font-medium"
            >
              <GithubIcon className="w-5 h-5" />
              <span>GitHub</span>
            </a>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="flex-1 max-w-4xl w-full mx-auto px-6 py-12 flex flex-col gap-10">
        
        {/* Intro */}
        <div className="text-center sm:text-left flex flex-col gap-3">
          <h1 className="text-4xl font-extrabold text-gray-900 tracking-tight leading-tight">
            Preencha seus documentos em segundos
          </h1>
          <p className="text-lg text-gray-500 max-w-2xl font-light">
            Suba um modelo de documento com marcadores em chaves, como <code className="bg-gray-100 text-blue-600 px-1.5 py-0.5 rounded font-mono font-semibold">{`{{nome}}`}</code> ou <code className="bg-gray-100 text-blue-600 px-1.5 py-0.5 rounded font-mono font-semibold">{`{nome}`}</code>, e preencha os dados localmente no seu navegador.
          </p>
        </div>

        {/* Zona de Upload / Visualizador */}
        <section className="bg-white border border-[#e5e7eb] rounded-2xl shadow-sm overflow-hidden transition-all duration-300 hover:shadow-md">
          
          {/* Se nenhum arquivo foi selecionado e não está processando */}
          {!file && !isParsing && (
            <div
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onDrop={handleDrop}
              onClick={triggerFileInput}
              className={`p-12 border-2 border-dashed rounded-2xl m-4 cursor-pointer transition-all duration-300 text-center flex flex-col items-center justify-center gap-4 ${
                isDragging
                  ? "border-blue-500 bg-blue-50/50 scale-[0.99]"
                  : "border-gray-300 hover:border-blue-400 hover:bg-gray-50/50"
              }`}
            >
              <input
                type="file"
                ref={fileInputRef}
                onChange={(e) => e.target.files?.[0] && handleFileChange(e.target.files[0])}
                accept=".docx,.odt,.xlsx,.ods,.txt,.csv,.md"
                className="hidden"
              />
              <div className="bg-blue-50 text-blue-600 p-4 rounded-full flex items-center justify-center">
                <UploadCloud size={32} />
              </div>
              <div className="flex flex-col gap-1">
                <p className="font-semibold text-gray-800 text-base">
                  Arraste seu modelo para cá ou clique para explorar
                </p>
                <p className="text-xs text-gray-400">
                  Suporta arquivos .docx, .odt, .xlsx, .ods, .txt, .csv, .md (Máximo 20MB)
                </p>
              </div>
            </div>
          )}

          {/* Animação de Parsing */}
          {isParsing && (
            <div className="py-20 flex flex-col items-center justify-center gap-4">
              <RefreshCw size={36} className="text-blue-600 animate-spin" />
              <p className="font-medium text-gray-600 text-sm">Analisando tags do documento...</p>
            </div>
          )}

          {/* Erro de Processamento */}
          {error && !template && (
            <div className="p-6 m-4 bg-red-50 border border-red-200 rounded-xl flex items-start gap-3">
              <AlertCircle className="text-red-500 shrink-0 mt-0.5" size={20} />
              <div>
                <h3 className="font-semibold text-red-800 text-sm">Erro de Leitura</h3>
                <p className="text-xs text-red-600 mt-1 leading-relaxed">{error}</p>
                <button
                  onClick={handleReset}
                  className="mt-3 px-3 py-1.5 bg-white border border-red-200 text-red-700 font-semibold rounded-lg text-xs hover:bg-red-100 transition-colors"
                >
                  Tentar Outro Arquivo
                </button>
              </div>
            </div>
          )}

          {/* Arquivo Carregado e Mapeado */}
          {file && template && (
            <div className="p-6 flex flex-col gap-6">
              
              {/* Header do arquivo carregado */}
              <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4 border-b border-[#f3f4f6] pb-5">
                <div className="flex items-center gap-3">
                  <div className="bg-gray-100 text-gray-600 p-3 rounded-xl flex items-center justify-center">
                    {template.fileType === "xlsx" || template.fileType === "ods" ? (
                      <FileSpreadsheet size={24} className="text-emerald-600" />
                    ) : (
                      <FileText size={24} className="text-blue-600" />
                    )}
                  </div>
                  <div>
                    <h3 className="font-bold text-gray-800 text-base break-all leading-tight">
                      {template.filename}
                    </h3>
                    <p className="text-xs text-gray-400 mt-0.5">
                      Tipo: <span className="uppercase font-semibold">{template.fileType}</span> • 
                      Tamanho: {(file.size / 1024).toFixed(1)} KB • 
                      <span className="ml-1 text-blue-600 font-semibold">
                        {template.tags.length} marcador(es)
                      </span>
                    </p>
                  </div>
                </div>
                <button
                  onClick={handleReset}
                  className="flex items-center gap-1.5 px-3 py-1.5 border border-gray-200 text-gray-600 hover:text-red-600 hover:bg-red-50 hover:border-red-100 rounded-lg text-xs font-semibold transition-all duration-200"
                >
                  <Trash2 size={13} />
                  Limpar Arquivo
                </button>
              </div>

              {/* Se não encontrou marcadores */}
              {template.tags.length === 0 ? (
                <div className="py-8 text-center flex flex-col items-center justify-center gap-3">
                  <AlertCircle size={32} className="text-amber-500" />
                  <p className="font-semibold text-gray-700 text-sm">
                    Nenhum marcador detectado neste documento.
                  </p>
                  <p className="text-xs text-gray-400 max-w-sm">
                    Certifique-se de que colocou os marcadores como <code className="bg-gray-50 text-gray-600 px-1 py-0.5 rounded">{`{{nome}}`}</code> ou <code className="bg-gray-50 text-gray-600 px-1 py-0.5 rounded">{`{nome}`}</code> no corpo do texto.
                  </p>
                  <button
                    onClick={handleReset}
                    className="mt-2 px-4 py-2 bg-blue-600 text-white font-semibold rounded-lg text-xs hover:bg-blue-700 transition-colors"
                  >
                    Subir Outro Arquivo
                  </button>
                </div>
              ) : (
                /* Formulário Dinâmico de preenchimento */
                <form onSubmit={handleSubmit} className="flex flex-col gap-6">
                  
                  {/* Atalhos do Formulário */}
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-semibold uppercase tracking-wider text-gray-400">
                      Preencha os Campos Abaixo
                    </span>
                    <button
                      type="button"
                      onClick={handlePreFillMockData}
                      className="flex items-center gap-1.5 px-3 py-1 bg-blue-50 text-blue-700 hover:bg-blue-100 rounded-lg text-xs font-semibold transition-all duration-200"
                    >
                      <Sparkles size={12} />
                      Dados de Exemplo
                    </button>
                  </div>

                  {/* Grid de Inputs */}
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    {template.tags.map((tag) => (
                      <div key={tag} className="flex flex-col gap-1.5">
                        <label className="text-xs font-bold text-gray-500 uppercase tracking-tight break-words">
                          {tag.replace(/_/g, " ")}
                        </label>
                        <input
                          type="text"
                          value={formData[tag] || ""}
                          onChange={(e) => {
                            setFormData({ ...formData, [tag]: e.target.value });
                            setSuccess(false);
                          }}
                          placeholder={`Digite o valor para {${tag}}`}
                          required
                          className="px-3.5 py-2.5 bg-[#fafafa] border border-gray-200 rounded-xl text-sm focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-100 focus:border-blue-500 transition-all placeholder:text-gray-300 font-medium"
                        />
                      </div>
                    ))}
                  </div>

                  {/* Mensagem de Erro do Renderizador */}
                  {error && (
                    <div className="p-3.5 bg-red-50 border border-red-200 text-red-700 rounded-xl text-xs flex items-center gap-2">
                      <AlertCircle size={16} className="shrink-0" />
                      <span>{error}</span>
                    </div>
                  )}

                  {/* Mensagem de Sucesso */}
                  {success && (
                    <div className="p-3.5 bg-emerald-50 border border-emerald-200 text-emerald-800 rounded-xl text-xs flex items-center gap-2 animate-fadeIn">
                      <CheckCircle2 size={16} className="shrink-0 text-emerald-600" />
                      <span>Documento preenchido e baixado com sucesso!</span>
                    </div>
                  )}

                  {/* Ações */}
                  <div className="border-t border-[#f3f4f6] pt-5 flex items-center justify-end gap-3">
                    <button
                      type="submit"
                      disabled={isGenerating}
                      className="flex items-center justify-center gap-2 px-6 py-3 bg-blue-600 hover:bg-blue-700 disabled:bg-blue-300 text-white rounded-xl text-sm font-bold shadow-sm transition-all duration-200 w-full sm:w-auto"
                    >
                      {isGenerating ? (
                        <>
                          <RefreshCw size={16} className="animate-spin" />
                          Gerando Documento...
                        </>
                      ) : (
                        <>
                          <Download size={16} />
                          Gerar e Baixar Documento
                        </>
                      )}
                    </button>
                  </div>
                </form>
              )}
            </div>
          )}
        </section>

        {/* Templates Rápidos para Download e Teste */}
        <section className="flex flex-col gap-4">
          <h2 className="text-sm font-bold text-gray-400 uppercase tracking-wider">
            Não tem um modelo em mãos? Baixe um de teste:
          </h2>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <button
              onClick={downloadSampleTxt}
              className="p-4 bg-white border border-gray-200 rounded-xl hover:border-blue-200 hover:bg-blue-50/10 flex items-center gap-3 text-left transition-all group"
            >
              <div className="bg-blue-50 text-blue-600 p-2.5 rounded-lg group-hover:bg-blue-100 transition-colors">
                <FileText size={20} />
              </div>
              <div>
                <span className="font-bold text-sm text-gray-800 block">Modelo de Contrato (.txt)</span>
                <span className="text-xs text-gray-400 font-light">Contém 7 tags: nome_contratante, valor_servico...</span>
              </div>
            </button>

            <button
              onClick={downloadSampleXlsx}
              className="p-4 bg-white border border-gray-200 rounded-xl hover:border-emerald-200 hover:bg-emerald-50/10 flex items-center gap-3 text-left transition-all group"
            >
              <div className="bg-emerald-50 text-emerald-600 p-2.5 rounded-lg group-hover:bg-emerald-100 transition-colors">
                <FileSpreadsheet size={20} />
              </div>
              <div>
                <span className="font-bold text-sm text-gray-800 block">Modelo de Recibo (.xlsx)</span>
                <span className="text-xs text-gray-400 font-light">Contém 6 tags: nome_pagador, valor_recebido...</span>
              </div>
            </button>
          </div>
        </section>

        {/* Seção FAQ e Instruções */}
        <section className="bg-white border border-[#e5e7eb] rounded-2xl p-6 flex flex-col gap-5">
          <div className="flex items-center gap-2 border-b border-[#f3f4f6] pb-3">
            <HelpCircle size={20} className="text-gray-400" />
            <h2 className="font-bold text-gray-800 text-base">Instruções e Como Funciona</h2>
          </div>

          <div className="flex flex-col gap-2">
            {[
              {
                q: "Como estruturar os marcadores no meu documento?",
                a: "Basta escrever os marcadores entre chaves duplas ou chaves simples diretamente no seu texto ou nas células da planilha. Exemplos válidos: {{nome}}, {{data_nascimento}}, {valor_total}, {CPF}. Evite espaços especiais dentro das chaves, use caracteres alfanuméricos e sublinhados."
              },
              {
                q: "Por que arquivos .doc antigos não são aceitos?",
                a: "Arquivos .doc e .xls utilizam uma estrutura binária legada da Microsoft que é extremamente difícil de decodificar e remontar localmente no navegador de forma limpa. Para usá-los, basta abrir o arquivo no Word/Excel (ou LibreOffice) e salvá-lo como 'Documento do Word (.docx)' ou 'Pasta de Trabalho do Excel (.xlsx)'."
              },
              {
                q: "Meus arquivos são enviados para algum servidor?",
                a: "Não! A privacidade é um pilar do PreencheFácil. Todo o processamento (extração, leitura e montagem do novo arquivo) é feito de forma 100% local no próprio JavaScript do seu navegador. Seus arquivos e dados digitados nunca saem do seu computador."
              }
            ].map((item, idx) => (
              <div key={idx} className="border-b border-[#f3f4f6] last:border-0 pb-3 last:pb-0">
                <button
                  onClick={() => toggleHelp(idx)}
                  className="w-full flex items-center justify-between text-left py-2 font-bold text-sm text-gray-700 hover:text-gray-900 transition-colors"
                >
                  <span>{item.q}</span>
                  {showHelpId === idx ? <ChevronUp size={16} /> : <ChevronDown size={16} />}
                </button>
                {showHelpId === idx && (
                  <p className="text-xs leading-relaxed text-gray-500 pt-1 pb-2">
                    {item.a}
                  </p>
                )}
              </div>
            ))}
          </div>
        </section>

      </main>

      {/* Footer */}
      <footer className="border-t border-[#e5e7eb] bg-white py-6 mt-12">
        <div className="max-w-4xl mx-auto px-6 flex flex-col sm:flex-row items-center justify-between gap-4 text-xs text-gray-400">
          <span>&copy; {new Date().getFullYear()} PreencheFácil. Processamento 100% privado e local.</span>
          <div className="flex gap-4">
            <span className="font-semibold text-blue-600">Firebase App Hosting Ready</span>
          </div>
        </div>
      </footer>
    </div>
  );
}

// Pequeno helper de ícone de GitHub
function GithubIcon(props: React.SVGProps<SVGSVGElement>) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="currentColor"
      {...props}
    >
      <path d="M12 0C5.37 0 0 5.37 0 12c0 5.3 3.438 9.8 8.205 11.385.6.11.82-.26.82-.577v-2.234c-3.338.724-4.042-1.61-4.042-1.61C4.422 18.07 3.633 17.7 3.633 17.7c-1.087-.744.084-.729.084-.729 1.205.084 1.838 1.236 1.838 1.236 1.07 1.835 2.809 1.305 3.495.998.108-.776.417-1.305.76-1.605-2.665-.3-5.466-1.332-5.466-5.93 0-1.31.465-2.38 1.235-3.22-.135-.303-.54-1.523.105-3.176 0 0 1.005-.322 3.3 1.23.96-.267 1.98-.399 3-.405 1.02.006 2.04.138 3 .405 2.28-1.552 3.285-1.23 3.285-1.23.645 1.653.24 2.873.12 3.176.765.84 1.23 1.91 1.23 3.22 0 4.61-2.805 5.625-5.475 5.92.42.36.81 1.096.81 2.22v3.293c0 .319.22.694.825.576C20.565 21.795 24 17.3 24 12c0-6.63-5.37-12-12-12z" />
    </svg>
  );
}
