/*
 * sheet-merge core
 * Pure table logic, no DOM. Loaded as a classic script so index.html can be
 * opened straight from disk (file://) without a server.
 */
(function (root) {
	'use strict';

	function cell(value) {
		if (value === null || value === undefined) return '';
		return String(value);
	}

	function headerName(value, index) {
		const name = cell(value).trim();
		return name === '' ? '列' + (index + 1) : name;
	}

	/** Sheets of a workbook as tables, using the global XLSX. */
	function workbookTables(workbook, fileName, allSheets) {
		const names = allSheets ? workbook.SheetNames : [workbook.SheetNames[0]];
		return names.map(function (sheetName) {
			const sheet = workbook.Sheets[sheetName];
			const rows = XLSX.utils.sheet_to_json(sheet, {
				header: 1,
				raw: false,
				defval: '',
				blankrows: false,
			});
			return {
				name: allSheets ? fileName + ' · ' + sheetName : fileName,
				rows: rows,
			};
		});
	}

	/**
	 * Merge tables.
	 * options: {hasHeader, unionHeaders, trim, dropEmpty, dedupe}
	 * returns {headers, rows, width}
	 */
	function mergeTables(tables, options) {
		const opts = options || {};
		const hasHeader = opts.hasHeader !== false;
		const unionHeaders = opts.unionHeaders !== false;
		const trim = !!opts.trim;
		const dropEmpty = !!opts.dropEmpty;
		const dedupe = !!opts.dedupe;

		const headers = [];
		if (hasHeader) {
			for (const table of tables) {
				const first = table.rows[0] || [];
				if (unionHeaders) {
					for (let i = 0; i < first.length; i++) {
						const name = headerName(first[i], i);
						if (headers.indexOf(name) === -1) headers.push(name);
					}
				} else if (headers.length === 0) {
					for (let i = 0; i < first.length; i++) {
						headers.push(headerName(first[i], i));
					}
				}
			}
		}

		const width = hasHeader ? headers.length : widest(tables);
		const rows = [];
		const seen = new Set();

		for (const table of tables) {
			const dataRows = hasHeader ? table.rows.slice(1) : table.rows;
			const fileHeaders = hasHeader ? table.rows[0] || [] : [];
			const indexOf = hasHeader
				? mapHeaders(fileHeaders, headers, unionHeaders)
				: null;

			for (const raw of dataRows) {
				let row;
				if (hasHeader) {
					row = new Array(width).fill('');
					for (let i = 0; i < raw.length; i++) {
						const target = indexOf[i];
						if (target !== undefined && target >= 0 && target < width) {
							row[target] = cell(raw[i]);
						}
					}
				} else {
					row = [];
					for (let i = 0; i < width; i++) row.push(cell(raw[i]));
				}

				if (trim) row = row.map(function (value) { return value.trim(); });
				if (dropEmpty && row.every(function (value) { return value === ''; })) {
					continue;
				}
				if (dedupe) {
					const key = row.join('\u0001');
					if (seen.has(key)) continue;
					seen.add(key);
				}
				rows.push(row);
			}
		}

		return {
			headers: hasHeader ? headers : numberedHeaders(width),
			rows: rows,
			width: width,
			hasHeader: hasHeader,
		};
	}

	function widest(tables) {
		let width = 0;
		for (const table of tables) {
			for (const row of table.rows) {
				if (row.length > width) width = row.length;
			}
		}
		return width;
	}

	function numberedHeaders(width) {
		const out = [];
		for (let i = 0; i < width; i++) out.push('列' + (i + 1));
		return out;
	}

	function mapHeaders(fileHeaders, headers, unionHeaders) {
		const map = [];
		for (let i = 0; i < fileHeaders.length; i++) {
			if (!unionHeaders) {
				map.push(i);
				continue;
			}
			map.push(headers.indexOf(headerName(fileHeaders[i], i)));
		}
		return map;
	}

	root.SheetCore = {
		cell: cell,
		headerName: headerName,
		mergeTables: mergeTables,
		workbookTables: workbookTables,
		numberedHeaders: numberedHeaders,
	};
})(typeof window !== 'undefined' ? window : globalThis);
