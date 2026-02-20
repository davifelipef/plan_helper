document.addEventListener("DOMContentLoaded", function () {

    let workbook;
    let dadosAtuais = [];

    const anoSelect = document.getElementById("ano");
    const guiaSelect = document.getElementById("guia");
    const disciplinaSelect = document.getElementById("disciplina");
    const bimestreSelect = document.getElementById("bimestre");
    const semanaInicioSelect = document.getElementById("semanaInicio");
    const semanaFimSelect = document.getElementById("semanaFim");
    const btnProcessar = document.getElementById("btnProcessar");

    anoSelect.addEventListener("change", carregarArquivo);
    guiaSelect.addEventListener("change", carregarDisciplinas);
    bimestreSelect.addEventListener("change", carregarSemanas);
    btnProcessar.addEventListener("click", processar);

    async function carregarArquivo() {
        const ano = anoSelect.value;
        if (!ano) return;

        const response = await fetch("data/" + ano);
        const arrayBuffer = await response.arrayBuffer();

        workbook = XLSX.read(arrayBuffer, { type: "array" });

        guiaSelect.innerHTML = "";

        workbook.SheetNames.forEach(nome => {
            const option = document.createElement("option");
            option.value = nome;
            option.textContent = nome;
            guiaSelect.appendChild(option);
        });
    }

    function carregarDisciplinas() {
        const guia = guiaSelect.value;
        if (!guia) return;

        const sheet = workbook.Sheets[guia];
        const json = XLSX.utils.sheet_to_json(sheet);
        dadosAtuais = json;

        const disciplinas = [
            ...new Set(
                json
                    .map(r => r["Nome do componente"])
                    .filter(nome => 
                        nome !== undefined &&
                        nome !== null &&
                        String(nome).trim() !== ""
                    )
                    .map(nome => String(nome).trim())
            )
        ];

        disciplinaSelect.innerHTML = "";

        disciplinas.forEach(d => {
            const option = document.createElement("option");
            option.value = d;
            option.textContent = d;
            disciplinaSelect.appendChild(option);
        });
    }

    function carregarSemanas() {
        const bimestre = bimestreSelect.value;
        if (!bimestre) return;

        const semanas = [
            ...new Set(
                dadosAtuais
                    .filter(r => String(r["Bimestre"]) === bimestre)
                    .map(r => Number(r["Semana"]))
            )
        ].sort((a, b) => a - b);

        semanaInicioSelect.innerHTML = "";
        semanaFimSelect.innerHTML = "";

        semanas.forEach(s => {
            const opt1 = document.createElement("option");
            opt1.value = s;
            opt1.textContent = s;
            semanaInicioSelect.appendChild(opt1);

            const opt2 = document.createElement("option");
            opt2.value = s;
            opt2.textContent = s;
            semanaFimSelect.appendChild(opt2);
        });
    }

    function extrairNumeroAula(titulo) {
        const match = titulo.match(/Aula\s+(\d+)/);
        return match ? match[1] : "";
    }

    function limparNomeArquivo(nome) {
        return nome.replace(/[\\/:*?"<>|]/g, "");
    }

    function processar() {

        const anoArquivo = anoSelect.value;
        const anoLabel = anoArquivo.includes("ano1") ? "ANO1" : "ANO2";
        const guia = guiaSelect.value;
        const disciplina = disciplinaSelect.value;
        const bimestre = bimestreSelect.value;
        const semanaInicio = Number(semanaInicioSelect.value);
        const semanaFim = Number(semanaFimSelect.value);

        if (!disciplina || !bimestre || !semanaInicio || !semanaFim) {
            alert("Preencha todos os campos.");
            return;
        }

        if (semanaFim < semanaInicio) {
            alert("Semana final não pode ser menor que semana inicial.");
            return;
        }

        const resultado = [];

        dadosAtuais.forEach(r => {
            if (
                r["Nome do componente"] === disciplina &&
                String(r["Bimestre"]) === bimestre &&
                r["Semana"] >= semanaInicio &&
                r["Semana"] <= semanaFim
            ) {

                const numeroAula = extrairNumeroAula(r["Título da aula"]);

                const codigo =
                    `[${guia}]` +
                    anoLabel +
                    r["Código componente"] +
                    "B" + r["Bimestre"] +
                    "S" + r["Semana"] +
                    "A" + numeroAula;

                let habilidades = "";
                if (r["Habilidades técnicas"])
                    habilidades += r["Habilidades técnicas"].trim();
                if (r["Habilidades socioemocionais"])
                    habilidades += " " + r["Habilidades socioemocionais"].trim();

                resultado.push({
                    Aula: codigo,
                    Habilidade: habilidades.trim(),
                    Conteúdo: r["Título da aula"]
                });
            }
        });

        const novaPlanilha = XLSX.utils.json_to_sheet(resultado);
        const novoWorkbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(novoWorkbook, novaPlanilha, "Resultado");

        const nomeLimpo = limparNomeArquivo(disciplina);
        const nomeArquivo =
            `${nomeLimpo} - Semanas ${semanaInicio} a ${semanaFim}.xlsx`;

        XLSX.writeFile(novoWorkbook, nomeArquivo);
    }
});