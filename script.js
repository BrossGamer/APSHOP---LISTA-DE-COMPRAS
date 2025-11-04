// script.js

document.addEventListener('DOMContentLoaded', () => {
    // Referências dos elementos DOM
    const itemForm = document.getElementById('itemForm');
    const itemNameInput = document.getElementById('itemName');
    const itemQuantityInput = document.getElementById('itemQuantity');
    const itemPriceInput = document.getElementById('itemPrice');
    const itemList = document.getElementById('itemList');
    const totalAmountSpan = document.getElementById('totalAmount');
    const emptyListMessage = document.getElementById('emptyListMessage');
    const clearListBtn = document.getElementById('clearListBtn');
    const saveListBtn = document.getElementById('saveListBtn');
    
    // Referências para o tema
    const themeToggle = document.getElementById('themeToggle');
    const themeIcon = document.getElementById('themeIcon');
    const htmlElement = document.documentElement;

    let shoppingList = [];
    let isEditing = false;
    let editingItemId = null;

    // --- FUNÇÕES DE LÓGICA DE TEMA ---

    /**
     * Alterna a classe 'dark' no <html> e salva a preferência.
     */
    const toggleTheme = () => {
        if (htmlElement.classList.contains('dark')) {
            htmlElement.classList.remove('dark');
            localStorage.setItem('theme', 'light');
            updateThemeIcon('moon'); // Oferecer modo escuro
        } else {
            htmlElement.classList.add('dark');
            localStorage.setItem('theme', 'dark');
            updateThemeIcon('sun'); // Oferecer modo claro
        }
        // É importante re-renderizar a lista para garantir que os estilos do tema
        // em elementos dinâmicos sejam aplicados imediatamente
        renderList(); 
    };

    /**
     * Atualiza o ícone do botão de tema
     */
    const updateThemeIcon = (iconName) => {
        themeIcon.setAttribute('data-feather', iconName);
        feather.replace();
    };

    /**
     * Define o ícone inicial na carga da página
     */
    const setInitialThemeIcon = () => {
        if (htmlElement.classList.contains('dark')) {
            updateThemeIcon('sun');
        } else {
            updateThemeIcon('moon');
        }
    };


    // --- FUNÇÕES DE LÓGICA DA LISTA ---

    /**
     * Carrega a lista do LocalStorage e renderiza.
     */
    const loadList = () => {
        const storedList = localStorage.getItem('APSHOPList');
        if (storedList) {
            shoppingList = JSON.parse(storedList);
            renderList();
        }
    };

    /**
     * Calcula o total de TODOS os itens na lista, independente do status 'completed'.
     */
    const calculateTotal = () => {
        const total = shoppingList.reduce((acc, item) => {
            return acc + (parseFloat(item.price) * parseInt(item.quantity));
        }, 0);
        
        totalAmountSpan.textContent = total.toFixed(2).replace('.', ','); // Formato brasileiro
    };

    /**
     * Converte os dados da lista de compras em um arquivo XLSX e força o download.
     */
    const exportToExcel = () => {
        if (shoppingList.length === 0) {
            alert('A lista de compras está vazia. Adicione itens antes de exportar.');
            return;
        }

        // 1. Mapear e preparar os dados para o formato da planilha
        const dataForExport = [
            // Cabeçalho da planilha
            ["Item", "Quantidade", "Preço Unitário (R$)", "Subtotal (R$)", "Comprado?"],
            
            // Linhas de dados
            ...shoppingList.map(item => [
                item.name,
                item.quantity,
                parseFloat(item.price).toFixed(2).replace('.', ','),
                (parseFloat(item.price) * parseInt(item.quantity)).toFixed(2).replace('.', ','),
                item.completed ? 'Sim' : 'Não'
            ])
        ];

        // 2. Adicionar a linha de Total Geral
        const totalGeral = shoppingList.reduce((acc, item) => {
            return acc + (parseFloat(item.price) * parseInt(item.quantity));
        }, 0).toFixed(2).replace('.', ',');

        dataForExport.push([]); // Linha em branco
        dataForExport.push(["TOTAL GERAL", "", "", totalGeral, ""]);

        // 3. Criar o Workbook (Livro de planilhas)
        const ws = XLSX.utils.aoa_to_sheet(dataForExport);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Lista de Compras");

        // 4. Gerar o nome do arquivo com a data
        const date = new Date().toLocaleDateString('pt-BR').replace(/\//g, '-');
        const filename = `APSHOP_Lista_Compras_${date}.xlsx`;

        // 5. Forçar o download do arquivo
        XLSX.writeFile(wb, filename);

        alert(`Lista exportada com sucesso como "${filename}"!`);
    };

    /**
     * Habilita o modo de edição no formulário
     */
    const startEditMode = (item) => {
        isEditing = true;
        editingItemId = item.id;

        itemNameInput.value = item.name;
        itemQuantityInput.value = item.quantity;
        itemPriceInput.value = item.price;
        
        const submitButton = itemForm.querySelector('button[type="submit"]');
        submitButton.innerHTML = '<i data-feather="check-circle" class="mr-2 w-5 h-5"></i> Salvar Edição';
        submitButton.classList.remove('bg-primary-app', 'hover:bg-indigo-600', 'dark:bg-indigo-500', 'dark:hover:bg-indigo-700');
        submitButton.classList.add('bg-secondary-app', 'hover:bg-green-600', 'dark:bg-green-600', 'dark:hover:bg-green-700');

        itemNameInput.focus();
        feather.replace();
    };

    /**
     * Desabilita o modo de edição
     */
    const exitEditMode = () => {
        isEditing = false;
        editingItemId = null;

        itemNameInput.value = '';
        itemQuantityInput.value = '1';
        itemPriceInput.value = '';

        const submitButton = itemForm.querySelector('button[type="submit"]');
        submitButton.innerHTML = '<i data-feather="plus-circle" class="mr-2 w-5 h-5"></i> Adicionar à Lista';
        submitButton.classList.remove('bg-secondary-app', 'hover:bg-green-600', 'dark:bg-green-600', 'dark:hover:bg-green-700');
        submitButton.classList.add('bg-primary-app', 'hover:bg-indigo-600', 'dark:bg-indigo-500', 'dark:hover:bg-indigo-700');

        feather.replace();
    };

    /**
     * Renderiza a lista completa no DOM.
     */
    const renderList = () => {
        itemList.innerHTML = ''; 

        if (shoppingList.length === 0) {
            emptyListMessage.style.display = 'block';
            itemList.appendChild(emptyListMessage);
            calculateTotal();
            localStorage.setItem('APSHOPList', JSON.stringify(shoppingList));
            return;
        }

        emptyListMessage.style.display = 'none';

        // Ordena para colocar os itens não concluídos primeiro (melhor visual)
        const sortedList = [...shoppingList].sort((a, b) => a.completed - b.completed);

        sortedList.forEach(item => {
            const li = document.createElement('li');
            li.id = `item-${item.id}`;
            li.classList.add(
                'flex', 'items-center', 'justify-between', 'p-3', 'rounded-xl', 
                'transition', 'duration-150', 'border', 'border-gray-200', 'shadow-sm',
                'dark:bg-gray-700', 'dark:border-gray-600' // Classes Dark Mode para LI
            );
            
            // Adiciona a classe visual de concluído
            if (item.completed) {
                li.classList.add('completed-item');
            }

            li.innerHTML = `
                <div class="flex items-center flex-1 min-w-0">
                    <input type="checkbox" ${item.completed ? 'checked' : ''} 
                           data-item-id="${item.id}"
                           class="toggle-completed w-5 h-5 text-secondary-app bg-gray-100 border-gray-300 rounded focus:ring-secondary-app mr-3 cursor-pointer dark:bg-gray-600 dark:border-gray-500 dark:ring-offset-gray-700">
                    
                    <div class="flex-1 min-w-0">
                        <span class="block text-base font-semibold truncate text-gray-800 dark:text-dark-text">${item.name}</span>
                        <span class="block text-sm text-gray-500 dark:text-gray-400">
                            ${item.quantity} unid. 
                            ${item.price > 0 ? `(R$ ${parseFloat(item.price).toFixed(2).replace('.', ',')})` : ''}
                        </span>
                    </div>
                </div>

                <div class="flex items-center space-x-2">
                    <span class="text-sm font-bold text-primary-app min-w-[70px] text-right dark:text-indigo-400">
                        R$ ${(parseFloat(item.price) * parseInt(item.quantity)).toFixed(2).replace('.', ',')}
                    </span>
                    
                    <button class="edit-btn text-primary-app hover:text-indigo-700 p-2 rounded-full hover:bg-indigo-100 dark:text-indigo-400 dark:hover:bg-indigo-900" 
                            data-item-id="${item.id}">
                        <i data-feather="edit-2" class="w-4 h-4"></i>
                    </button>

                    <button class="delete-btn text-red-500 hover:text-red-700 p-2 rounded-full hover:bg-red-100 dark:text-red-400 dark:hover:bg-red-900" 
                            data-item-id="${item.id}">
                        <i data-feather="trash-2" class="w-4 h-4"></i>
                    </button>
                </div>
            `;
            
            itemList.appendChild(li);
        });

        feather.replace(); 
        calculateTotal();
        localStorage.setItem('APSHOPList', JSON.stringify(shoppingList));
    };


    // --- EVENT LISTENERS ---

    // 1. Alternar Tema
    themeToggle.addEventListener('click', toggleTheme);

    // 2. Adicionar/Salvar Item (Lida com adição e edição)
    itemForm.addEventListener('submit', (e) => {
        e.preventDefault();

        const name = itemNameInput.value.trim();
        const quantity = parseInt(itemQuantityInput.value) || 1;
        const price = parseFloat(itemPriceInput.value) || 0;

        if (name === '') {
            alert('Por favor, insira o nome do item.');
            return;
        }

        if (isEditing) {
            // MODO EDIÇÃO
            const itemIndex = shoppingList.findIndex(item => item.id === editingItemId);
            if (itemIndex > -1) {
                shoppingList[itemIndex].name = name;
                shoppingList[itemIndex].quantity = quantity;
                shoppingList[itemIndex].price = price.toFixed(2);
            }
            exitEditMode();
        } else {
            // MODO ADIÇÃO
            const newItem = {
                id: Date.now(),
                name,
                quantity,
                price: price.toFixed(2),
                completed: false
            };
            shoppingList.push(newItem);
            
            itemNameInput.value = '';
            itemPriceInput.value = '';
        }
        
        renderList();
        itemNameInput.focus();
    });

    // 3. Ações na Lista (Deletar, Marcar/Desmarcar e EDITAR)
    itemList.addEventListener('click', (e) => {
        const target = e.target;
        const id = parseInt(target.closest('[data-item-id]')?.dataset.itemId);
        
        // Ação de Deletar
        if (target.closest('.delete-btn')) {
            shoppingList = shoppingList.filter(item => item.id !== id);
            renderList();
            return;
        }

        // Ação de Editar
        if (target.closest('.edit-btn')) {
            const itemToEdit = shoppingList.find(item => item.id === id);
            if (itemToEdit) {
                startEditMode(itemToEdit);
            }
            return;
        }

        // Ação de Marcar/Desmarcar como Concluído
        const toggleCheckbox = target.closest('.toggle-completed');
        if (toggleCheckbox) {
            const item = shoppingList.find(item => item.id === id);
            if (item) {
                item.completed = toggleCheckbox.checked;
                renderList(); 
            }
        }
    });
    
    // 4. Limpar Tudo
    clearListBtn.addEventListener('click', () => {
        if (confirm('Tem certeza que deseja limpar TODA a lista? Essa ação não pode ser desfeita.')) {
            shoppingList = [];
            localStorage.removeItem('APSHOPList');
            renderList();
            exitEditMode();
        }
    });

    // 5. Salvar Lista (no LocalStorage E Exportar Excel)
    const saveListAndExport = () => {
        localStorage.setItem('APSHOPList', JSON.stringify(shoppingList));
        exportToExcel();
    }

    saveListBtn.addEventListener('click', saveListAndExport);

    // Inicialização
    loadList();
    setInitialThemeIcon();
});