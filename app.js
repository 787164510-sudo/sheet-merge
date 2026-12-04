(function () {
	'use strict';

	const state = { tables: [], result: null, nextId: 1 };

	const $ = function (id) { return document.getElementById(id); };
	const drop = $('drop');
	const input = $('file');
	const filesBox = $('files');
	const fileList = $('file-list');
	const fileCount = $('file-count');
	const status = $('status');
	const rowsLabel = $('rows');
	const preview = $('preview');
	const empty = $('empty');
	const exportXlsx = $('export-xlsx');
	const exportCsv = $('export-csv');

	const opt = {
		header: $('opt-header'),
		union: $('opt-union'),
		trim: $('opt-trim'),
		empty: $('opt-empty'),
		dedupe: $('opt-dedupe'),
		sheets: $('opt-sheets'),
	};

	function options() {
		return {
			hasHeader: opt.header.checked,
			unionHeaders: opt.union.checked,
			trim: opt.trim.checked,
			dropEmpty: opt.empty.checked,
			dedupe: opt.dedupe.checked,
		};
	}

	function decodeText(buffer) {
		try {
			return new TextDecoder('utf-8', { fatal: true }).decode(buffer);
		} catch (error) {
			try {
				return new TextDecoder('gbk').decode(buffer);
			} catch (fallback) {
				return new TextDecoder('utf-8').decode(buffer);
			}
		}
	}

	async function readTables(file) {
		const buffer = await file.arrayBuffer();
		let workbook;
		if (/\.csv$/i.test(file.name)) {
			workbook = XLSX.read(decodeText(buffer), { type: 'string' });
		} else {
			workbook = XLSX.read(buffer, { type: 'array' });
		}
		return SheetCore.workbookTables(workbook, file.name, opt.sheets.checked);
	}

	function formatSize(bytes) {
		if (bytes < 1024) return bytes + ' B';
		if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(0) + ' KB';
		return (bytes / 1024 / 1024).toFixed(1) + ' MB';
	}

	function renderFiles() {
		fileList.textContent = '';
		state.tables.forEach(function (table) {
			const item = document.createElement('li');
			const name = document.createElement('span');
			name.className = 'name';
			name.textContent = table.name;
			const meta = document.createElement('span');
			meta.className = 'meta';
			meta.textContent = formatSize(table.size) + ' · ' + table.rowCount + ' 行';
			item.appendChild(name);
			item.appendChild(meta);
			fileList.appendChild(item);
		});
		fileCount.textContent = state.tables.length + ' 个文件';
		filesBox.hidden = state.tables.length === 0;
	}

	function setStatus(message, tone) {
		status.textContent = message;
		status.style.color = tone === 'error' ? 'var(--danger)' : '';
	}

	function renderPreview(result) {
		const head = preview.tHead.rows[0];
		const body = preview.tBodies[0];
		head.textContent = '';
		body.textContent = '';

		if (!result || result.rows.length === 0) {
			empty.hidden = false;
			empty.textContent = result ? '没有数据行（检查表头选项）' : '合并结果会显示在这里';
			preview.hidden = true;
			rowsLabel.textContent = '';
			return;
		}

		empty.hidden = true;
		preview.hidden = false;

		result.headers.forEach(function (name) {
			const th = document.createElement('th');
			th.textContent = name;
			head.appendChild(th);
		});

		const limit = Math.min(result.rows.length, 100);
		for (let i = 0; i < limit; i++) {
			const tr = document.createElement('tr');
			for (let j = 0; j < result.headers.length; j++) {
				const td = document.createElement('td');
				td.textContent = result.rows[i][j] || '';
				td.title = result.rows[i][j] || '';
				tr.appendChild(td);
			}
			body.appendChild(tr);
		}

		rowsLabel.textContent =
			result.rows.length + ' 行 × ' + result.headers.length + ' 列' +
			(result.rows.length > limit ? '（预览前 ' + limit + ' 行）' : '');
	}

	function merge() {
		if (state.tables.length === 0) {
			state.result = null;
			renderPreview(null);
			exportXlsx.disabled = true;
			exportCsv.disabled = true;
			setStatus('等待文件');
			return;
		}
		try {
			state.result = SheetCore.mergeTables(state.tables, options());
			renderPreview(state.result);
			exportXlsx.disabled = state.result.rows.length === 0;
			exportCsv.disabled = state.result.rows.length === 0;
			setStatus('已合并 ' + state.tables.length + ' 个文件');
		} catch (error) {
			console.error(error);
			setStatus('合并失败：' + (error && error.message ? error.message : error), 'error');
		}
	}

	async function addFiles(fileListLike) {
		const chosen = Array.from(fileListLike || []);
		if (chosen.length === 0) return;
		setStatus('正在读取…');
		for (const file of chosen) {
			if (file.size > 20 * 1024 * 1024) {
				setStatus(file.name + ' 超过 20 MB，跳过了', 'error');
				continue;
			}
			try {
				const tables = await readTables(file);
				tables.forEach(function (table) {
					table.id = state.nextId++;
					table.size = file.size;
					table.rowCount = Math.max(table.rows.length - (opt.header.checked ? 1 : 0), 0);
					state.tables.push(table);
				});
			} catch (error) {
				console.error(error);
				setStatus('读不了 ' + file.name + '：' + (error && error.message ? error.message : error), 'error');
			}
		}
		renderFiles();
		merge();
	}

	function stamp() {
		const now = new Date();
		const pad = function (value) { return String(value).padStart(2, '0'); };
		return (
			now.getFullYear() +
			pad(now.getMonth() + 1) +
			pad(now.getDate()) + '_' +
			pad(now.getHours()) +
			pad(now.getMinutes())
		);
	}

	function exportData() {
		const result = state.result;
		if (!result) return null;
		const data = (result.hasHeader ? [result.headers] : []).concat(result.rows);
		return { data: data, name: '合并结果_' + stamp() };
	}

	function downloadXlsx() {
		const packed = exportData();
		if (!packed) return;
		const sheet = XLSX.utils.aoa_to_sheet(packed.data);
		const workbook = XLSX.utils.book_new();
		XLSX.utils.book_append_sheet(workbook, sheet, '合并结果');
		XLSX.writeFile(workbook, packed.name + '.xlsx');
	}

	function downloadCsv() {
		const packed = exportData();
		if (!packed) return;
		const sheet = XLSX.utils.aoa_to_sheet(packed.data);
		const csv = XLSX.utils.sheet_to_csv(sheet);
		const blob = new Blob(['\ufeff' + csv], { type: 'text/csv;charset=utf-8' });
		const url = URL.createObjectURL(blob);
		const link = document.createElement('a');
		link.href = url;
		link.download = packed.name + '.csv';
		document.body.appendChild(link);
		link.click();
		link.remove();
		setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
	}

	drop.addEventListener('click', function () { input.click(); });
	drop.addEventListener('keydown', function (event) {
		if (event.key === 'Enter' || event.key === ' ') {
			event.preventDefault();
			input.click();
		}
	});
	drop.addEventListener('dragover', function (event) {
		event.preventDefault();
		drop.classList.add('over');
	});
	drop.addEventListener('dragleave', function () { drop.classList.remove('over'); });
	drop.addEventListener('drop', function (event) {
		event.preventDefault();
		drop.classList.remove('over');
		addFiles(event.dataTransfer.files);
	});
	input.addEventListener('change', function () {
		addFiles(input.files);
		input.value = '';
	});

	$('clear').addEventListener('click', function () {
		state.tables = [];
		state.result = null;
		renderFiles();
		merge();
	});

	Object.keys(opt).forEach(function (key) {
		opt[key].addEventListener('change', function () {
			if (key === 'header') {
				state.tables.forEach(function (table) {
					table.rowCount = Math.max(table.rows.length - (opt.header.checked ? 1 : 0), 0);
				});
				renderFiles();
			}
			merge();
		});
	});

	exportXlsx.addEventListener('click', downloadXlsx);
	exportCsv.addEventListener('click', downloadCsv);

	merge();
})();
