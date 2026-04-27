/* Compliance Extractor — Frontend Logic */
(function() {
    const $ = id => document.getElementById(id);
    let selectedFiles = [];

    // --- UPLOAD ZONE ---
    const zone = $('upload-zone');
    const fileInput = $('file-input');

    zone.addEventListener('click', () => fileInput.click());
    zone.addEventListener('dragover', e => { e.preventDefault(); zone.classList.add('dragover'); });
    zone.addEventListener('dragleave', () => zone.classList.remove('dragover'));
    zone.addEventListener('drop', e => {
        e.preventDefault(); zone.classList.remove('dragover');
        addFiles(Array.from(e.dataTransfer.files).filter(f => f.name.toLowerCase().endsWith('.pdf')));
    });
    fileInput.addEventListener('change', () => {
        addFiles(Array.from(fileInput.files));
        fileInput.value = '';
    });

    function addFiles(files) {
        files.forEach(f => {
            if (!selectedFiles.some(sf => sf.name === f.name && sf.size === f.size)) {
                selectedFiles.push(f);
            }
        });
        renderFileList();
    }

    function renderFileList() {
        const container = $('file-list-container');
        const list = $('file-list');
        if (selectedFiles.length === 0) {
            container.style.display = 'none';
            return;
        }
        container.style.display = 'block';
        $('file-count').textContent = selectedFiles.length;
        list.innerHTML = selectedFiles.map((f, i) => `
            <div class="file-item">
                <span class="file-icon"><svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg></span>
                <span class="file-name">${f.name}</span>
                <span class="file-size">${(f.size/1024).toFixed(0)} KB</span>
                <button class="remove-file" data-idx="${i}" title="Remove">✕</button>
            </div>
        `).join('');

        list.querySelectorAll('.remove-file').forEach(btn => {
            btn.addEventListener('click', e => {
                selectedFiles.splice(+e.target.dataset.idx, 1);
                renderFileList();
            });
        });
    }

    $('clear-files').addEventListener('click', () => { selectedFiles = []; renderFileList(); });

    // --- PROCESS ---
    $('process-btn').addEventListener('click', async () => {
        if (selectedFiles.length === 0) return;

        $('upload-section').style.display = 'none';
        $('processing-section').style.display = 'block';
        $('results-section').style.display = 'none';

        const fill = $('progress-fill');
        fill.style.width = '10%';

        const formData = new FormData();
        selectedFiles.forEach(f => formData.append('files[]', f));

        // Animate progress
        let pct = 10;
        const interval = setInterval(() => {
            pct = Math.min(pct + Math.random() * 15, 85);
            fill.style.width = pct + '%';
        }, 400);

        try {
            const res = await fetch('/upload', { method: 'POST', body: formData });
            const data = await res.json();
            clearInterval(interval);
            fill.style.width = '100%';

            setTimeout(() => {
                $('processing-section').style.display = 'none';
                showResults(data);
            }, 500);
        } catch(err) {
            clearInterval(interval);
            alert('Error processing files: ' + err.message);
            $('processing-section').style.display = 'none';
            $('upload-section').style.display = 'block';
        }
    });

    // --- RESULTS ---
    function showResults(data) {
        $('results-section').style.display = 'block';

        // Stats
        const results = data.results || [];
        const pf = results.filter(r => r.doc_type === 'PF_RECEIPT');
        const ecr = results.filter(r => r.doc_type === 'ECR_CHALLAN');
        const esic = results.filter(r => r.doc_type === 'ESIC');
        const tds = results.filter(r => r.doc_type === 'TDS');
        const delayed = results.filter(r => r.delay_status === 'Yes').length;
        const ontime = results.filter(r => r.delay_status === 'No').length;

        $('stats-grid').innerHTML = `
            <div class="stat-card"><div class="stat-label">Total Processed</div><div class="stat-value blue">${data.processed}</div></div>
            <div class="stat-card"><div class="stat-label">PF Payments</div><div class="stat-value blue">${pf.length}</div></div>
            <div class="stat-card"><div class="stat-label">ECR Challans</div><div class="stat-value purple">${ecr.length}</div></div>
            <div class="stat-card"><div class="stat-label">ESIC Payments</div><div class="stat-value purple">${esic.length}</div></div>
            <div class="stat-card"><div class="stat-label">TDS Challans</div><div class="stat-value orange">${tds.length}</div></div>
            <div class="stat-card"><div class="stat-label">On Time</div><div class="stat-value green">${ontime}</div></div>
            <div class="stat-card"><div class="stat-label">Delayed</div><div class="stat-value red">${delayed}</div></div>
            ${data.failed ? `<div class="stat-card"><div class="stat-label">Failed</div><div class="stat-value red">${data.failed}</div></div>` : ''}
        `;

        // Download
        if (data.download_url) {
            $('download-btn').href = data.download_url;
            $('output-filename').textContent = data.output_file;
        }

        // Tabs & Tables
        const types = [
            { key: 'PF_RECEIPT', label: 'PF Payment', data: pf },
            { key: 'ECR_CHALLAN', label: 'PF ECR', data: ecr },
            { key: 'ESIC', label: 'ESIC', data: esic },
            { key: 'TDS', label: 'TDS', data: tds }
        ].filter(t => t.data.length > 0);

        const tabs = $('preview-tabs');
        tabs.innerHTML = types.map((t, i) =>
            `<button class="tab-btn ${i===0?'active':''}" data-type="${t.key}">${t.label} (${t.data.length})</button>`
        ).join('');

        tabs.querySelectorAll('.tab-btn').forEach(btn => {
            btn.addEventListener('click', () => {
                tabs.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
                btn.classList.add('active');
                renderTable(btn.dataset.type, results);
            });
        });

        if (types.length > 0) renderTable(types[0].key, results);

        // Errors
        if (data.errors && data.errors.length > 0) {
            $('errors-card').style.display = 'block';
            $('errors-list').innerHTML = data.errors.map(e =>
                `<div class="error-item"><strong>${e.file}:</strong> ${e.error}</div>`
            ).join('');
        }
    }

    function renderTable(type, allResults) {
        const records = allResults.filter(r => r.doc_type === type);
        const container = $('table-container');

        let headers, rowFn;

        switch(type) {
            case 'PF_RECEIPT':
                headers = ['#','Establishment','Code','Wage Month','Members','Total','A/C-1 EPF','A/C-2 Admin','A/C-10 EPS','A/C-21 EDLI','Payment Date','Due Date','Delay','Days','TRRN'];
                rowFn = (r,i) => [i+1, r.establishment_name, r.establishment_code, r.challan_period, r.total_members,
                    fmtAmt(r.total_amount), fmtAmt(r.ac1_epf), fmtAmt(r.ac2_admin), fmtAmt(r.ac10_eps), fmtAmt(r.ac21_edli),
                    r.payment_date||'', r.due_date||'', r.delay_status, r.delay_days||'', r.trrn||''];
                break;
            case 'ECR_CHALLAN':
                headers = ['#','Establishment','Code','Wage Month','Subscribers','Grand Total','Emp Share','Empr Share','Admin','TRRN','ECR ID','Generated'];
                rowFn = (r,i) => [i+1, r.establishment_name, r.establishment_code, r.challan_period, r.total_subscribers,
                    fmtAmt(r.grand_total), fmtAmt(r.ac1_employee_share), fmtAmt(r.ac1_employer_share), fmtAmt(r.ac2_admin),
                    r.trrn||'', r.ecr_id||'', r.generated_date||''];
                break;
            case 'ESIC':
                headers = ['#','Employer Name','Code','Challan Period','Amount','Payment Date','Due Date','Delay','Days','Challan No','Txn No'];
                rowFn = (r,i) => [i+1, r.employer_name, r.employer_code, r.challan_period, fmtAmt(r.amount_paid),
                    r.payment_date||'', r.due_date||'', r.delay_status, r.delay_days||'', r.challan_number||'', r.transaction_number||''];
                break;
            case 'TDS':
                headers = ['#','Name','TAN','AY','Nature','Total','Tax','Surcharge','Cess','Interest','Penalty','234E Fee','Deposit Date','CIN','Challan No'];
                rowFn = (r,i) => [i+1, r.name, r.tan, r.assessment_year, r.nature_of_payment, fmtAmt(r.total_amount),
                    fmtAmt(r.tax), fmtAmt(r.surcharge), fmtAmt(r.cess), fmtAmt(r.interest), fmtAmt(r.penalty), fmtAmt(r.fee_234e),
                    r.deposit_date||'', r.cin||'', r.challan_no||''];
                break;
        }

        let html = '<table class="data-table"><thead><tr>' +
            headers.map(h => `<th>${h}</th>`).join('') +
            '</tr></thead><tbody>';

        records.forEach((r, i) => {
            const vals = rowFn(r, i);
            html += '<tr>';
            vals.forEach((v, ci) => {
                let cls = '';
                if (headers[ci] === 'Delay') {
                    cls = v === 'Yes' ? 'delay-yes' : v === 'No' ? 'delay-no' : '';
                }
                html += `<td class="${cls}">${v ?? ''}</td>`;
            });
            html += '</tr>';
        });

        html += '</tbody></table>';
        container.innerHTML = html;
    }

    function fmtAmt(v) {
        if (v == null || v === '') return '';
        const n = Number(v);
        if (isNaN(n)) return v;
        return '₹ ' + n.toLocaleString('en-IN');
    }

    // --- NEW UPLOAD ---
    $('new-upload-btn').addEventListener('click', () => {
        selectedFiles = [];
        renderFileList();
        $('results-section').style.display = 'none';
        $('upload-section').style.display = 'block';
    });
})();
