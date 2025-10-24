 var gk_isXlsx = false;
        var gk_xlsxFileLookup = {};
        var gk_fileData = {};
        function filledCell(cell) {
          return cell !== '' && cell != null;
        }
        function loadFileData(filename) {
        if (gk_isXlsx && gk_xlsxFileLookup[filename]) {
            try {
                var workbook = XLSX.read(gk_fileData[filename], { type: 'base64' });
                var firstSheetName = workbook.SheetNames[0];
                var worksheet = workbook.Sheets[firstSheetName];

                // Convert sheet to JSON to filter blank rows
                var jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, blankrows: false, defval: '' });
                // Filter out blank rows (rows where all cells are empty, null, or undefined)
                var filteredData = jsonData.filter(row => row.some(filledCell));

                // Heuristic to find the header row by ignoring rows with fewer filled cells than the next row
                var headerRowIndex = filteredData.findIndex((row, index) =>
                  row.filter(filledCell).length >= filteredData[index + 1]?.filter(filledCell).length
                );
                // Fallback
                if (headerRowIndex === -1 || headerRowIndex > 25) {
                  headerRowIndex = 0;
                }

                // Convert filtered JSON back to CSV
                var csv = XLSX.utils.aoa_to_sheet(filteredData.slice(headerRowIndex)); // Create a new sheet from filtered array of arrays
                csv = XLSX.utils.sheet_to_csv(csv, { header: 1 });
                return csv;
            } catch (e) {
                console.error(e);
                return "";
            }
        }
        return gk_fileData[filename] || "";
        }
const products = [
            { id: 1, name: "Organic Apples", price: 2.99 },
            { id: 2, name: "Whole Grain Bread", price: 3.49 },
            { id: 3, name: "Free Range Eggs", price: 4.99 },
            { id: 4, name: "Almond Milk", price: 3.99 },
            { id: 5, name: "Avocado", price: 1.99 },
            { id: 6, name: "Salmon Fillet", price: 12.99 },
            { id: 7, name: "Quinoa", price: 5.99 },
            { id: 8, name: "Kale", price: 2.49 },
        ];

        const cart = [];
        const TAX_RATE = 0.08;

        const productSearch = document.getElementById('productSearch');
        const suggestions = document.getElementById('suggestions');
        const quantityInput = document.getElementById('quantity');
        const addItemBtn = document.getElementById('addItem');
        const cartBody = document.getElementById('cartBody');
        const subtotalEl = document.getElementById('subtotal');
        const taxEl = document.getElementById('tax');
        const totalEl = document.getElementById('total');
        const generateBillBtn = document.getElementById('generateBill');
        const historyList = document.getElementById('historyList');
        const voiceBtn = document.getElementById('voiceBtn');

        // Voice Recognition
        const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
        if (SpeechRecognition) {
            const recognition = new SpeechRecognition();
            recognition.continuous = false;
            recognition.lang = 'en-US';

            voiceBtn.addEventListener('click', () => {
                recognition.start();
                voiceBtn.style.background = '#ff5555';
            });

            recognition.onresult = (event) => {
                const transcript = event.results[0][0].transcript;
                productSearch.value = transcript;
                showSuggestions(transcript);
                voiceBtn.style.background = '#00ffcc';
            };

            recognition.onend = () => {
                voiceBtn.style.background = '#00ffcc';
            };
        } else {
            voiceBtn.style.display = 'none';
        }

        // Product Search and Suggestions
        productSearch.addEventListener('input', (e) => {
            const query = e.target.value.toLowerCase();
            showSuggestions(query);
        });

        function showSuggestions(query) {
            suggestions.innerHTML = '';
            if (query.trim() === '') {
                suggestions.style.display = 'none';
                return;
            }

            const filteredProducts = products.filter(p => p.name.toLowerCase().includes(query));
            filteredProducts.forEach(product => {
                const div = document.createElement('div');
                div.classList.add('suggestion-item');
                div.textContent = product.name;
                div.addEventListener('click', () => {
                    productSearch.value = product.name;
                    suggestions.style.display = 'none';
                });
                suggestions.appendChild(div);
            });

            suggestions.style.display = filteredProducts.length > 0 ? 'block' : 'none';
        }

        // Add Item to Cart
        addItemBtn.addEventListener('click', () => {
            const productName = productSearch.value.trim();
            const quantity = parseInt(quantityInput.value) || 1;
            const product = products.find(p => p.name.toLowerCase() === productName.toLowerCase());

            if (!product) {
                alert('Please select a valid product.');
                return;
            }

            if (quantity <= 0) {
                alert('Please enter a valid quantity.');
                return;
            }

            const cartItem = { ...product, quantity };
            cart.push(cartItem);
            updateCart();
            productSearch.value = '';
            quantityInput.value = '';
            suggestions.style.display = 'none';
        });

        // Update Cart Display
        function updateCart() {
            cartBody.innerHTML = '';
            let subtotal = 0;

            cart.forEach((item, index) => {
                const total = item.price * item.quantity;
                subtotal += total;

                const row = document.createElement('tr');
                row.innerHTML = `
                    <td>${item.name}</td>
                    <td>$${item.price.toFixed(2)}</td>
                    <td>${item.quantity}</td>
                    <td>$${total.toFixed(2)}</td>
                    <td><button class="delete-btn" data-index="${index}">Delete</button></td>
                `;
                cartBody.appendChild(row);
            });

            const tax = subtotal * TAX_RATE;
            const total = subtotal + tax;

            subtotalEl.textContent = subtotal.toFixed(2);
            taxEl.textContent = tax.toFixed(2);
            totalEl.textContent = total.toFixed(2);

            // Add delete event listeners
            document.querySelectorAll('.delete-btn').forEach(btn => {
                btn.addEventListener('click', (e) => {
                    const index = parseInt(e.target.dataset.index);
                    cart.splice(index, 1);
                    updateCart();
                });
            });
        }

        // Generate Bill and Save to History
        generateBillBtn.addEventListener('click', () => {
            if (cart.length === 0) {
                alert('Cart is empty.');
                return;
            }

            const bill = {
                date: new Date().toLocaleString(),
                items: [...cart],
                subtotal: parseFloat(subtotalEl.textContent),
                tax: parseFloat(taxEl.textContent),
                total: parseFloat(totalEl.textContent)
            };

            saveBillToHistory(bill);
            displayBillHistory();
            cart.length = 0;
            updateCart();
        });

        // Save Bill to Local Storage
        function saveBillToHistory(bill) {
            const history = JSON.parse(localStorage.getItem('billHistory') || '[]');
            history.push(bill);
            localStorage.setItem('billHistory', JSON.stringify(history));
        }

        // Display Bill History
        function displayBillHistory() {
            const history = JSON.parse(localStorage.getItem('billHistory') || '[]');
            historyList.innerHTML = '';

            history.forEach((bill, index) => {
                const billDiv = document.createElement('div');
                billDiv.classList.add('bill-record');
                billDiv.innerHTML = `
                    <p><strong>Bill #${index + 1}</strong> - ${bill.date}</p>
                    <p>Items: ${bill.items.map(item => `${item.name} (x${item.quantity})`).join(', ')}</p>
                    <p>Subtotal: $${bill.subtotal.toFixed(2)}</p>
                    <p>Tax (8%): $${bill.tax.toFixed(2)}</p>
                    <p>Total: $${bill.total.toFixed(2)}</p>
                `;
                historyList.appendChild(billDiv);
            });
        }

        // Initialize
        displayBillHistory();