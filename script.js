document.addEventListener('DOMContentLoaded', () => {
    const uploadInput = document.getElementById('uploadInput');
    const scanCameraBtn = document.getElementById('scanCamera');
    const dragDropArea = document.getElementById('dragDropArea');
    const loadingDiv = document.getElementById('loading');
    const resultTableContainer = document.getElementById('resultTableContainer');
    const resultBody = document.getElementById('resultBody');
    const exportExcelBtn = document.getElementById('exportExcel');

    let allScannedData = [];

    function parseSuratJalan(text) {
        const lines = text.split('\n').map(line => line.trim()).filter(line => line.length > 0);
        const fullText = text.toUpperCase();

        let data = {
            delivery_no: '',
            delivery_date: '',
            fo_no: '',
            means_of_trsp_no: '',
            ship_to_address: '',
            gross_weight: ''
        };

        const spjMatch = fullText.match(/(?:NOMOR\s*SJ|NO\.?\s*SPJ|DELIVERY\s*NO\.?|SJ\s*NO\.?)[\s:]*([A-Z0-9\.\-\/]{6,})/i);
        if (spjMatch) {
            data.delivery_no = spjMatch[1].trim();
        } else {
            const fallback = fullText.match(/(?:SJ|DN)\s*([A-Z0-9\.\-\/]{6,})/i);
            if (fallback) data.delivery_no = fallback[1].trim();
        }

        const dateMatch = fullText.match(/\b(\d{2}[-\/\.]\d{2}[-\/\.]\d{4})\b/);
        if (dateMatch) {
            data.delivery_date = dateMatch[1];
        }

        const foMatch = fullText.match(/(?:NO\.?\s*FO|F\/?O|ORDER|FO\s*NO\.?|NOMOR\s*PESANAN)[\s:]*([A-Z0-9\-]{6,})/i);
        if (foMatch) {
            data.fo_no = foMatch[1].trim();
        }

        // Cari Means of Trsp No dengan berbagai pattern
        const meansMatch = fullText.match(/(?:MEANS\s*OF\s*TR[AS]P\.?\s*NO\.?|MEANS\s*OF\s*TRSP\s*NO\.?)[\s:]*([A-Z0-9]+)/i);
        if (meansMatch) {
            data.means_of_trsp_no = meansMatch[1].trim();
        } else {
            // Fallback: cari plat nomor jika tidak ada label
            const plateMatch = fullText.match(/\b[A-Z]{1,2}\d{1,4}[A-Z]{1,3}\b/);
            if (plateMatch) {
                data.means_of_trsp_no = plateMatch[0];
            }
        }

        let shipToIndex = -1;
        const shipKeywords = ['SHIP TO', 'DELIVER TO', 'ALAMAT TUJUAN', 'TUJUAN', 'SHIP-TO'];
        for (let i = 0; i < lines.length; i++) {
            if (shipKeywords.some(kw => lines[i].toUpperCase().includes(kw))) {
                shipToIndex = i;
                break;
            }
        }
        if (shipToIndex !== -1) {
            let addressLines = [];
            for (let i = shipToIndex + 1; i <= Math.min(shipToIndex + 2, lines.length - 1); i++) {
                const lineTrim = lines[i].trim();
                if (lineTrim && !lineTrim.toUpperCase().includes('GROSS') && !lineTrim.toUpperCase().includes('WEIGHT')) {
                    addressLines.push(lineTrim);
                }
            }
            data.ship_to_address = addressLines.join(' ').substring(0, 80);
        }

        let weightFound = '';
        const weightMatch = fullText.match(/(\d{1,3}(?:\.\d{3})*,\d{2})/);
        if (weightMatch) weightFound = weightMatch[1];
        data.gross_weight = weightFound;

        return data;
    }

    async function scanImage(imageUrl) {
        loadingDiv.style.display = 'flex';

        try {
            const result = await Tesseract.recognize(
                imageUrl,
                'ind+eng',
                {
                    logger: info => console.log(`[OCR] ${info.status}: ${Math.round(info.progress * 100)}%`),
                }
            );

            const text = result.data.text;
            console.log('🔍 Raw OCR Text:\n', text); // 👈 BARIS BARU: tampilkan teks mentah

            const parsedData = parseSuratJalan(text);
            renderResultTable(parsedData);

        } catch (err) {
            console.error('OCR Error:', err);
            alert('Gagal memindai gambar!');
        } finally {
            loadingDiv.style.display = 'none';
            resultTableContainer.style.display = 'block';
        }
    }
    function renderResultTable(data) {
        allScannedData.push(data);
        const row = document.createElement('tr');

        const createCell = (value) => {
            const input = document.createElement('input');
            input.type = 'text';
            input.value = value || '';
            input.className = 'editable';
            const cell = document.createElement('td');
            cell.appendChild(input);
            return cell;
        };

        row.appendChild(createCell(data.delivery_no));
        row.appendChild(createCell(data.delivery_date));
        row.appendChild(createCell(data.fo_no));
        row.appendChild(createCell(data.means_of_trsp_no));
        row.appendChild(createCell(data.ship_to_address));
        row.appendChild(createCell(data.gross_weight));

        const actionCell = document.createElement('td');
        const deleteBtn = document.createElement('button');
        deleteBtn.textContent = '🗑️';
        deleteBtn.className = 'btn btn-delete';
        deleteBtn.onclick = () => row.remove();
        actionCell.appendChild(deleteBtn);
        row.appendChild(actionCell);

        resultBody.appendChild(row);
    }

    // 🎨 EXPORT EXCEL DENGAN STYLING PROFESIONAL
    exportExcelBtn.addEventListener('click', async () => {
        const tableRows = resultBody.querySelectorAll('tr');

        if (tableRows.length === 0) {
            alert('Tidak ada data untuk diekspor!');
            return;
        }

        const workbook = new ExcelJS.Workbook();
        const worksheet = workbook.addWorksheet('Surat Jalan', {
            pageSetup: { 
                paperSize: 9, 
                orientation: 'landscape',
                fitToPage: true,
                fitToWidth: 1,
                fitToHeight: 0
            }
        });

        // Header
        const headers = ['Delivery No.', 'Delivery Date', 'FO No', 'Means of Trsp No.', 'Ship-to address', 'Gross Weight (QTY)'];
        const headerRow = worksheet.addRow(headers);

        // 🎨 Styling Header
        headerRow.height = 25;
        headerRow.eachCell((cell) => {
            cell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FF4472C4' }
            };
            cell.font = {
                bold: true,
                color: { argb: 'FFFFFFFF' },
                size: 12
            };
            cell.alignment = {
                vertical: 'middle',
                horizontal: 'center'
            };
            cell.border = {
                top: { style: 'thin' },
                left: { style: 'thin' },
                bottom: { style: 'thin' },
                right: { style: 'thin' }
            };
        });

        // Data rows
        tableRows.forEach((tr, index) => {
            const inputs = tr.querySelectorAll('input.editable');
            if (inputs.length >= 6) {
                const rowData = [
                    inputs[0].value,
                    inputs[1].value,
                    inputs[2].value,
                    inputs[3].value,
                    inputs[4].value,
                    inputs[5].value
                ];
                const dataRow = worksheet.addRow(rowData);
                
                // 🎨 Styling Data Rows
                dataRow.height = 20;
                dataRow.eachCell((cell) => {
                    // Zebra striping
                    if (index % 2 === 0) {
                        cell.fill = {
                            type: 'pattern',
                            pattern: 'solid',
                            fgColor: { argb: 'FFF2F2F2' }
                        };
                    }
                    cell.alignment = {
                        vertical: 'middle',
                        horizontal: 'left',
                        wrapText: true
                    };
                    cell.border = {
                        top: { style: 'thin', color: { argb: 'FFD0D0D0' } },
                        left: { style: 'thin', color: { argb: 'FFD0D0D0' } },
                        bottom: { style: 'thin', color: { argb: 'FFD0D0D0' } },
                        right: { style: 'thin', color: { argb: 'FFD0D0D0' } }
                    };
                    cell.font = { size: 11 };
                });
            }
        });

        // Lebar kolom
        worksheet.columns = [
            { width: 20 },  // Delivery No.
            { width: 15 },  // Delivery Date
            { width: 15 },  // FO No
            { width: 22 },  // Means of Trsp No.
            { width: 45 },  // Ship-to address
            { width: 22 }   // Gross Weight
        ];

        // Auto filter
        worksheet.autoFilter = {
            from: 'A1',
            to: `F${tableRows.length + 1}`
        };

        // Freeze header
        worksheet.views = [
            { state: 'frozen', xSplit: 0, ySplit: 1 }
        ];

        // Download
        const buffer = await workbook.xlsx.writeBuffer();
        const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `Surat_Jalan_${new Date().toISOString().slice(0, 10).replace(/-/g, '')}.xlsx`;
        a.click();
        window.URL.revokeObjectURL(url);

        // Success message
        const successMsg = document.getElementById('successMessage');
        successMsg.style.display = 'inline-block';
        setTimeout(() => { successMsg.style.display = 'none'; }, 3000);
    });

    // Upload & Camera handlers
    uploadInput.addEventListener('change', (e) => {
        const file = e.target.files[0];
        if (!file || !file.type.startsWith('image/')) return;
        const reader = new FileReader();
        reader.onload = (ev) => scanImage(ev.target.result);
        reader.readAsDataURL(file);
        e.target.value = '';
    });

    ['dragover', 'dragenter'].forEach(evt => {
        dragDropArea.addEventListener(evt, (e) => {
            e.preventDefault();
            dragDropArea.style.backgroundColor = '#d6eaf8';
        });
    });

    ['dragleave', 'dragend'].forEach(evt => {
        dragDropArea.addEventListener(evt, () => {
            dragDropArea.style.backgroundColor = '#f8f9fa';
        });
    });

    dragDropArea.addEventListener('drop', (e) => {
        e.preventDefault();
        dragDropArea.style.backgroundColor = '#f8f9fa';
        const file = e.dataTransfer.files[0];
        if (file && file.type.startsWith('image/')) {
            const reader = new FileReader();
            reader.onload = (ev) => scanImage(ev.target.result);
            reader.readAsDataURL(file);
        }
    });

    scanCameraBtn.addEventListener('click', async () => {
        try {
            const stream = await navigator.mediaDevices.getUserMedia({ video: true });
            const video = document.createElement('video');
            video.srcObject = stream;
            video.play();

            video.addEventListener('loadedmetadata', () => {
                const canvas = document.createElement('canvas');
                const ctx = canvas.getContext('2d');
                canvas.width = video.videoWidth;
                canvas.height = video.videoHeight;
                ctx.drawImage(video, 0, 0);

                const imageUrl = canvas.toDataURL('image/png');
                scanImage(imageUrl);

                stream.getTracks().forEach(track => track.stop());
                video.remove();
            });
        } catch (err) {
            alert('Gagal akses kamera: ' + err.message);
        }
    });
});