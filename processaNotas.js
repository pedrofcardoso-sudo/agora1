const XLSX = require("xlsx");
const fs = require("fs");

function calcularMedia(notas) {
    const soma = notas.reduce((a, b) => a + b, 0);
    return soma / notas.length;
}


function definirMenção(media) {
    if (media >= 9) return "SS";
    else if (media >= 7) return "MS";
    else if (media >= 5) return "MM";
    else if (media >= 3) return "MI";
    else if (media >= 1) return "II";
    else return "SR";
}


const workbook = XLSX.readFile("alunos.xlsx");
const sheet = workbook.Sheets[workbook.SheetNames[0]];
const alunos = XLSX.utils.sheet_to_json(sheet);


let resultados = alunos.map(a => {
    const notas = [a["Nota 1"], a["Nota 2"], a["Nota 3"], a["Nota 4"]];
    const media = calcularMedia(notas);
    const menção = definirMenção(media);
    const situação = media >= 5 ? "Aprovado" : "Reprovado";

    return {
        Nome: a.Nome,
        Matrícula: a.Matrícula,
        Média: media.toFixed(2),
        Menção: menção,
        Situação: situação
    };
});

console.table(resultados);


let relatorio = "Relatório de Alunos\n\n";
resultados.forEach(r => {
    relatorio += `${r.Nome} - Matrícula: ${r.Matrícula} - Média: ${r.Média} - Menção: ${r.Menção} - ${r.Situação}\n`;
});
fs.writeFileSync("relatorio.txt", relatorio);
