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

    function criarOpcaoPadrao(select, texto = "Selecione...") {
        const option = document.createElement("option");
        option.value = "";
        option.textContent = texto;
        option.selected = true;
        option.disabled = true;
        select.appendChild(option);
    }

    function limparCampos() {
        guiaSelect.innerHTML = "";
        disciplinaSelect.innerHTML = "";
        semanaInicioSelect.innerHTML = "";
        semanaFimSelect.innerHTML = "";

        bimestreSelect.selectedIndex = 0;

        criarOpcaoPadrao(guiaSelect);
        criarOpcaoPadrao(disciplinaSelect);
        criarOpcaoPadrao(semanaInicioSelect);
        criarOpcaoPadrao(semanaFimSelect);

        dadosAtuais = [];
        workbook = null;
    }

    async function carregarArquivo() {
        limparCampos();

        const ano = anoSelect.value;
        if (!ano) return;

        const response = await fetch("data/" + ano);
        const arrayBuffer = await response.arrayBuffer();

        workbook = XLSX.read(arrayBuffer, { type: "array" });

        workbook.SheetNames.forEach(nome => {
            const option = document.createElement("option");
            option.value = nome;
            option.textContent = nome;
            guiaSelect.appendChild(option);
        });
    }

    function carregarDisciplinas() {
        const guia = guiaSelect.value;
        if (!guia || !workbook) return;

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
        criarOpcaoPadrao(disciplinaSelect);

        disciplinas.forEach(d => {
            const option = document.createElement("option");
            option.value = d;
            option.textContent = d;
            disciplinaSelect.appendChild(option);
        });
    }

    function carregarSemanas() {
        const bimestre = bimestreSelect.value;
        if (!bimestre || dadosAtuais.length === 0) return;

        const semanas = [
            ...new Set(
                dadosAtuais
                    .filter(r => String(r["Bimestre"]) === bimestre)
                    .map(r => Number(r["Semana"]))
            )
        ].sort((a, b) => a - b);

        semanaInicioSelect.innerHTML = "";
        semanaFimSelect.innerHTML = "";

        criarOpcaoPadrao(semanaInicioSelect);
        criarOpcaoPadrao(semanaFimSelect);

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

        if (!workbook || dadosAtuais.length === 0) {
            alert("Carregue um arquivo primeiro.");
            return;
        }

        const anoArquivo = anoSelect.value;
        const anoLabel = anoArquivo.includes("ano1") ? "ANO1" : "ANO2";
        const guia = guiaSelect.value;
        const disciplina = disciplinaSelect.value;
        const bimestre = bimestreSelect.value;
        const semanaInicio = Number(semanaInicioSelect.value);
        const semanaFim = Number(semanaFimSelect.value);

        if (!guia || !disciplina || !bimestre || !semanaInicio || !semanaFim) {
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

    // Inicializa selects com placeholder
    limparCampos();
});