/**
 * ===================================================================
 * textbook-ledger.js  教材台账
 * ===================================================================
 * 存储：sj_textbook_books_v1 = { 学期: [ 教材 ] }
 *   教材 = { id, no(编号), name, subject, grade, publisher, price, qty(期初), flows:[{date,type,qty,person,remark}], remark, createdAt }
 * 结存 = qty + Σ flowDir(type) × qty
 * 学期隔离：读写当前学期的数组；切学期看到的是另一份
 * ===================================================================
 */
SJ.onReady(function () {
    if (!SJ.Auth.guard()) return;
    var $content = Layout.render('textbook', { title: '教材台账', breadcrumb: '系统首页 / 教务处 / 教材台账' });
    var esc = SJ.Utils.escape;
    var KEY = SJ.KEYS.TEXTBOOK_BOOKS_V1 || 'sj_textbook_books_v1';
    var term = SJ.Utils.getCurrentTerm();

    var state = { kw: '', subject: '', gradeId: '' };
    var editingId = '';
    var flowId = '';

    // ===== 存取 =====
    function readAll() {
        var v = null;
        try { v = SJ.Store.getJSON(KEY); } catch (e) { v = null; }
        if (!v || typeof v !== 'object' || Array.isArray(v)) return {};
        return v;
    }
    function writeAll(obj) { try { SJ.Store.setJSON(KEY, obj); } catch (e) { SJ.Utils.alert('保存失败：' + (e && e.message ? e.message : e), 'error'); } }
    function listOfTerm() {
        var all = readAll();
        var nt = SJ.Utils.normTerm(term);
        var key = null;
        Object.keys(all).forEach(function (k) { if (SJ.Utils.normTerm(k) === nt) key = k; });
        if (!key) return [];
        return Array.isArray(all[key]) ? all[key] : [];
    }
    function saveTerm(list) {
        var all = readAll();
        var nt = SJ.Utils.normTerm(term);
        var key = null;
        Object.keys(all).forEach(function (k) { if (SJ.Utils.normTerm(k) === nt) key = k; });
        all[key || term] = list;
        writeAll(all);
    }

    function flowDir(t) {
        var s = String(t || '');
        if (/归还|入库|退回|采购|调入|盘盈|发放回收/.test(s)) return 1;
        if (/出库|借出|发放|领用|损坏|报废|损耗|丢失|调出|盘亏/.test(s)) return -1;
        return 0;
    }
    function stockOf(it) {
        var s = Number(it.qty) || 0;
        (it.flows || []).forEach(function (f) { s += flowDir(f.type) * (Number(f.qty) || 0); });
        return s;
    }
    function inQty(it) {
        var n = 0;
        (it.flows || []).forEach(function (f) { if (flowDir(f.type) > 0) n += Number(f.qty) || 0; });
        return n;
    }
    function outQty(it) {
        var n = 0;
        (it.flows || []).forEach(function (f) { if (flowDir(f.type) < 0) n += Number(f.qty) || 0; });
        return n;
    }
    function money(n) {
        n = Number(n) || 0;
        return n.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    function nextNo(list) {
        var max = 0;
        list.forEach(function (it) {
            var m = /^JC(\d+)$/.exec(String(it.no || ''));
            if (m) max = Math.max(max, parseInt(m[1], 10));
        });
        var n = max + 1;
        return 'JC' + ('000' + n).slice(-4);
    }

    // ===== 下拉数据 =====
    var grades = SJ.Dao.listByTerm(SJ.KEYS.GRADES, term) || [];
    var subjects = (SJ.Dao.list(SJ.KEYS.SUBJECTS) || []).filter(function (s) { return s.enabled !== false; });

    function fillSelects() {
        $('#tbk-subject').html('<option value="">（不指定）</option>' + subjects.map(function (s) {
            return '<option value="' + esc(s.name) + '">' + esc(s.name) + '</option>';
        }).join(''));
        $('#tbk-grade').html('<option value="">（不指定）</option>' + grades.map(function (g) {
            return '<option value="' + esc(g.name) + '">' + esc(g.name) + '</option>';
        }).join(''));
        var used = {};
        listOfTerm().forEach(function (it) { if (it.subject) used[it.subject] = 1; });
        var subjOpts = Object.keys(used).sort(function (a, b) { return a.localeCompare(b, 'zh-CN'); });
        $('#tbk-filter-subject').html('<option value="">全部学科</option>' + subjOpts.map(function (s) {
            return '<option value="' + esc(s) + '"' + (state.subject === s ? ' selected' : '') + '>' + esc(s) + '</option>';
        }).join(''));
        $('#tbk-filter-grade').html('<option value="">全部年级</option>' + grades.map(function (g) {
            return '<option value="' + esc(g.name) + '"' + (state.gradeId === g.name ? ' selected' : '') + '>' + esc(g.name) + '</option>';
        }).join(''));
    }

    // ===== 页面骨架 =====
    $content.html(
        '<div class="panel">' +
          '<div class="panel-toolbar">' +
            '<div class="search-box">' +
              '<input type="text" class="form-control form-control-sm" id="tbk-search" placeholder="🔍 编号 / 教材名称 / 出版社" style="width:220px;">' +
              '<select class="form-select form-select-sm" id="tbk-filter-subject" style="width:auto;min-width:110px;"></select>' +
              '<select class="form-select form-select-sm" id="tbk-filter-grade" style="width:auto;min-width:110px;"></select>' +
            '</div>' +
            '<div class="btn-group-action">' +
              '<button class="btn btn-sm btn-outline-secondary" id="tbk-template"><i class="bi bi-file-earmark-arrow-down"></i><span>下载模板</span></button>' +
              '<button class="btn btn-sm btn-outline-primary" id="tbk-import"><i class="bi bi-upload"></i><span>导入Excel</span></button>' +
              '<button class="btn btn-sm btn-outline-primary" id="tbk-export"><i class="bi bi-file-earmark-spreadsheet"></i><span>导出Excel</span></button>' +
              '<button class="btn btn-sm btn-primary" id="tbk-add"><i class="bi bi-plus-lg"></i><span>新增教材</span></button>' +
              '<div class="ds-more">' +
                '<button type="button" class="btn btn-sm btn-outline-secondary ds-more-btn" aria-haspopup="true" aria-expanded="false"><i class="bi bi-three-dots"></i><span>更多</span></button>' +
                '<div class="ds-menu">' +
                  '<div class="ds-menu-label">危险操作</div>' +
                  '<button type="button" class="ds-menu-item is-danger" id="tbk-clear"><i class="bi bi-trash3"></i><span>清除本学期台账</span></button>' +
                '</div>' +
              '</div>' +
            '</div>' +
          '</div>' +
          '<div class="tbk-chips" id="tbk-stats"></div>' +
          '<div class="table-card">' +
            '<table class="data-table table-sm mb-0 tbk-table">' +
              '<thead><tr>' +
                '<th style="width:52px;">序号</th>' +
                '<th style="width:86px;">编号</th>' +
                '<th>教材名称</th>' +
                '<th style="width:96px;">学科</th>' +
                '<th style="width:90px;">年级</th>' +
                '<th style="width:150px;">出版社</th>' +
                '<th style="width:80px;text-align:right;">单价</th>' +
                '<th style="width:70px;text-align:right;">期初</th>' +
                '<th style="width:66px;text-align:right;">入库</th>' +
                '<th style="width:66px;text-align:right;">出库</th>' +
                '<th style="width:70px;text-align:right;">结存</th>' +
                '<th style="width:58px;text-align:right;">码洋</th>' +
                '<th style="width:200px;">操作</th>' +
              '</tr></thead>' +
              '<tbody id="tbk-tbody"></tbody>' +
            '</table>' +
          '</div>' +
        '</div>'
    );

    function filtered(list) {
        var kw = state.kw.replace(/\s/g, '');
        return list.filter(function (it) {
            if (state.subject && it.subject !== state.subject) return false;
            if (state.gradeId && it.grade !== state.gradeId) return false;
            if (kw) {
                var text = [it.no, it.name, it.publisher, it.subject, it.grade].join('|');
                if (text.indexOf(kw) < 0) return false;
            }
            return true;
        });
    }

    function render() {
        var all = listOfTerm();
        var list = filtered(all);
        var totalQty = 0, totalValue = 0;
        all.forEach(function (it) {
            var st = stockOf(it);
            totalQty += st;
            totalValue += st * (Number(it.price) || 0);
        });
        $('#tbk-stats').html(
            '<span class="tbk-chip">品种 <b>' + all.length + '</b></span>' +
            '<span class="tbk-chip">结存总册数 <b>' + totalQty + '</b></span>' +
            '<span class="tbk-chip">库存码洋 <b>¥' + money(totalValue) + '</b></span>' +
            '<span class="tbk-chip">当前学期 <b>' + esc(term) + '</b></span>'
        );
        SJ.Utils.emptyActionGuard(all.length === 0, ['#tbk-export'], ['#tbk-clear']);

        if (!list.length) {
            $('#tbk-tbody').html('<tr><td colspan="13" class="empty-tip">' +
                (all.length ? '没有匹配的教材' : '本学期还没有教材台账，点「新增教材」或「导入Excel」开始') + '</td></tr>');
            return;
        }
        var html = '';
        list.forEach(function (it, i) {
            var st = stockOf(it);
            html += '<tr data-id="' + esc(it.id) + '">' +
                '<td>' + (i + 1) + '</td>' +
                '<td class="tbk-no">' + esc(it.no || '') + '</td>' +
                '<td><b>' + esc(it.name || '') + '</b>' + (it.remark ? '<div class="tbk-no">' + esc(it.remark) + '</div>' : '') + '</td>' +
                '<td>' + esc(it.subject || '—') + '</td>' +
                '<td>' + esc(it.grade || '—') + '</td>' +
                '<td class="tbk-no">' + esc(it.publisher || '—') + '</td>' +
                '<td class="tbk-mono">' + money(it.price) + '</td>' +
                '<td class="tbk-mono">' + (Number(it.qty) || 0) + '</td>' +
                '<td class="tbk-mono" style="color:var(--ds-ok,#237804);">' + (inQty(it) || '') + '</td>' +
                '<td class="tbk-mono" style="color:var(--ds-danger,#cf1322);">' + (outQty(it) || '') + '</td>' +
                '<td class="tbk-mono ' + (st <= 0 ? 'tbk-stock-zero' : '') + '"><b>' + st + '</b></td>' +
                '<td class="tbk-mono">' + money(st * (Number(it.price) || 0)) + '</td>' +
                '<td>' +
                    '<button class="btn btn-outline-primary btn-sm me-1 tbk-flow" data-id="' + esc(it.id) + '">出入库</button>' +
                    '<button class="btn btn-outline-secondary btn-sm me-1 tbk-edit" data-id="' + esc(it.id) + '">编辑</button>' +
                    '<button class="btn btn-outline-danger btn-sm tbk-del" data-id="' + esc(it.id) + '">删除</button>' +
                '</td>' +
            '</tr>';
        });
        $('#tbk-tbody').html(html);
    }

    // ===== 新增 / 编辑 =====
    function openModal(id) {
        editingId = id || '';
        var it = id ? listOfTerm().filter(function (x) { return x.id === id; })[0] : null;
        $('#tbkModalTitle').text(it ? '编辑教材' : '新增教材');
        $('#tbk-name').val(it ? (it.name || '') : '');
        $('#tbk-subject').val(it ? (it.subject || '') : '');
        $('#tbk-grade').val(it ? (it.grade || '') : '');
        $('#tbk-publisher').val(it ? (it.publisher || '') : '');
        $('#tbk-price').val(it ? (Number(it.price) || 0) : 0);
        $('#tbk-qty').val(it ? (Number(it.qty) || 0) : 0);
        $('#tbk-remark').val(it ? (it.remark || '') : '');
        bootstrap.Modal.getOrCreateInstance(document.getElementById('tbkModal')).show();
    }
    $(document).on('click', '#tbk-add', function () { openModal(''); });
    $(document).on('click', '.tbk-edit', function () { openModal(String($(this).data('id'))); });

    $(document).on('click', '#tbk-save', function () {
        var name = String($('#tbk-name').val() || '').trim();
        if (!name) { SJ.Utils.alert('请填写教材名称', 'warning'); return; }
        var list = listOfTerm();
        var rec = {
            name: name,
            subject: $('#tbk-subject').val() || '',
            grade: $('#tbk-grade').val() || '',
            publisher: String($('#tbk-publisher').val() || '').trim(),
            price: Math.round((Number($('#tbk-price').val()) || 0) * 100) / 100,
            qty: Math.max(0, Number($('#tbk-qty').val()) || 0),
            remark: String($('#tbk-remark').val() || '').trim()
        };
        if (editingId) {
            var hit = list.filter(function (x) { return x.id === editingId; })[0];
            if (hit) Object.keys(rec).forEach(function (k) { hit[k] = rec[k]; });
        } else {
            rec.id = SJ.Utils.genId('TB');
            rec.no = nextNo(list);
            rec.flows = [];
            rec.createdAt = new Date().toISOString();
            list.push(rec);
        }
        saveTerm(list);
        bootstrap.Modal.getInstance(document.getElementById('tbkModal')).hide();
        fillSelects();
        render();
        SJ.Utils.alert(editingId ? '已保存' : '已新增教材「' + name + '」', 'success');
    });

    $(document).on('click', '.tbk-del', function () {
        var id = String($(this).data('id'));
        var list = listOfTerm();
        var it = list.filter(function (x) { return x.id === id; })[0];
        if (!it) return;
        if (SJ.AdminGuard && typeof SJ.AdminGuard.pass === 'function'
            && !SJ.AdminGuard.pass('删除教材', this, 'click')) return;
        SJ.Utils.confirm('确定删除教材「' + it.name + '」及其 ' + (it.flows || []).length + ' 条出入库流水吗？\n此操作不可恢复！', function () {
            saveTerm(list.filter(function (x) { return x.id !== id; }));
            fillSelects();
            render();
            SJ.Utils.alert('已删除', 'success');
        });
    });

    // ===== 出入库 =====
    $(document).on('click', '.tbk-flow', function () {
        var id = String($(this).data('id'));
        var it = listOfTerm().filter(function (x) { return x.id === id; })[0];
        if (!it) return;
        flowId = id;
        $('#tbk-flow-who').html('<b>' + esc(it.name) + '</b> · 当前结存 <b>' + stockOf(it) + '</b> 册（期初 ' + (Number(it.qty) || 0) + '）');
        $('#tbk-flow-type').val('入库');
        $('#tbk-flow-qty').val('');
        $('#tbk-flow-date').val(new Date().toISOString().slice(0, 10));
        $('#tbk-flow-person').val('');
        $('#tbk-flow-remark').val('');
        renderFlowHistory(it);
        bootstrap.Modal.getOrCreateInstance(document.getElementById('tbkFlowModal')).show();
    });

    function renderFlowHistory(it) {
        var flows = (it.flows || []).slice().reverse();
        if (!flows.length) { $('#tbk-flow-history').html('<div class="text-muted" style="font-size:12px;">暂无出入库记录</div>'); return; }
        $('#tbk-flow-history').html('<div style="font-weight:600;font-size:12px;margin-bottom:4px;">历史流水（最多显示 12 条）</div>' +
            flows.slice(0, 12).map(function (f) {
                var d = flowDir(f.type);
                return '<div style="font-size:12px;line-height:1.8;">' +
                    esc(f.date || '') + ' · ' + esc(f.type || '') + ' <b style="color:' + (d > 0 ? 'var(--ds-ok,#237804)' : 'var(--ds-danger,#cf1322)') + ';">' +
                    (d > 0 ? '+' : '-') + (Number(f.qty) || 0) + '</b>' +
                    (f.person ? ' · ' + esc(f.person) : '') + (f.remark ? ' · ' + esc(f.remark) : '') + '</div>';
            }).join(''));
    }

    $(document).on('click', '#tbk-flow-save', function () {
        var list = listOfTerm();
        var it = list.filter(function (x) { return x.id === flowId; })[0];
        if (!it) return;
        var type = $('#tbk-flow-type').val() || '入库';
        var qty = Number($('#tbk-flow-qty').val());
        if (!qty || qty <= 0) { SJ.Utils.alert('请填写正确的数量', 'warning'); return; }
        if (flowDir(type) < 0 && stockOf(it) < qty) {
            SJ.Utils.alert('当前结存只有 ' + stockOf(it) + ' 册，出库 ' + qty + ' 册不合理', 'warning');
            return;
        }
        it.flows = it.flows || [];
        it.flows.push({
            date: $('#tbk-flow-date').val() || SJ.Utils.today(),
            type: type,
            qty: qty,
            person: String($('#tbk-flow-person').val() || '').trim(),
            remark: String($('#tbk-flow-remark').val() || '').trim()
        });
        saveTerm(list);
        bootstrap.Modal.getInstance(document.getElementById('tbkFlowModal')).hide();
        render();
        SJ.Utils.alert('已登记' + type + ' ' + qty + ' 册', 'success');
    });

    $(document).on('click', '#tbk-clear', function () {
        var list = listOfTerm();
        if (!list.length) { SJ.Utils.alert('本学期没有教材台账数据', 'info'); return; }
        if (SJ.AdminGuard && typeof SJ.AdminGuard.pass === 'function'
            && !SJ.AdminGuard.pass('清除教材台账', this, 'click')) return;
        SJ.Utils.confirm('确定清除 ' + term + ' 的 ' + list.length + ' 条教材台账（含全部出入库流水）吗？\n其他学期的台账不受影响，此操作不可恢复！', function () {
            saveTerm([]);
            fillSelects();
            render();
            SJ.Utils.alert('已清除本学期教材台账', 'success');
        });
    });

    // ===== 导出 / 模板 =====
    var HEADERS = ['序号', '编号', '教材名称', '学科', '年级', '出版社', '单价', '期初数量', '入库', '出库', '结存', '码洋', '备注'];
    var COLS = HEADERS.length;

    function rowsOf(list) {
        return list.map(function (it, i) {
            var st = stockOf(it);
            return [i + 1, it.no || '', it.name || '', it.subject || '', it.grade || '', it.publisher || '',
                Number(it.price) || 0, Number(it.qty) || 0, inQty(it), outQty(it), st,
                Math.round(st * (Number(it.price) || 0) * 100) / 100, it.remark || ''];
        });
    }

    $(document).on('click', '#tbk-export', function () {
        if (!window.XLSX || !window.ExcelExport) { SJ.Utils.alert('导出组件未加载，请刷新页面后重试', 'warning'); return; }
        var all = listOfTerm();
        if (!all.length) { SJ.Utils.alert('本学期没有可导出的教材台账', 'warning'); return; }
        var list = filtered(all);
        var aoa = [[ExcelExport.buildExportTitle(term, '教材台账')], HEADERS.slice()].concat(rowsOf(list));
        var ws = XLSX.utils.aoa_to_sheet(aoa);
        var foot = ExcelExport.appendFooterRows(aoa, COLS, (SJ.SCHOOL && SJ.SCHOOL.nameCN) || '');
        ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: COLS - 1 } }].concat(foot.merges);
        ws['!cols'] = ExcelExport.autoColWidths(aoa, 1, aoa.length);
        ExcelExport.applyStandardSheetStyle(ws, COLS, aoa.length, { leftAlignCols: [2, 5] });
        var wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '教材台账');
        ExcelExport.saveWorkbook(wb, ExcelExport.makeFileName(term, '教材台账', '导出'));
        SJ.Utils.alert('导出成功', 'success');
    });

    $(document).on('click', '#tbk-template', function () {
        if (!window.XLSX || !window.ExcelExport) { SJ.Utils.alert('导出组件未加载，请刷新页面后重试', 'warning'); return; }
        var aoa = [[ExcelExport.buildExportTitle(term, '教材台账导入模板')], HEADERS.slice()];
        for (var i = 0; i < 20; i++) aoa.push([i + 1, '', '', '', '', '', '', '', '', '', '', '', '']);
        var ws = XLSX.utils.aoa_to_sheet(aoa);
        ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: COLS - 1 } }];
        ws['!cols'] = ExcelExport.autoColWidths(aoa, 1, aoa.length);
        ExcelExport.applyStandardSheetStyle(ws, COLS, aoa.length, { hasFooter: false, leftAlignCols: [2, 5] });
        var wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '教材台账');
        ExcelExport.saveWorkbook(wb, ExcelExport.makeFileName(term, '教材台账导入模板', '模板'));
    });

    // ===== 导入 =====
    var $file = $('<input type="file" id="tbk-import-file" accept=".xlsx,.xls" style="display:none;">');
    $('body').append($file);
    $(document).on('click', '#tbk-import', function () { $('#tbk-import-file').click(); });

    $(document).on('change', '#tbk-import-file', function () {
        var file = this.files && this.files[0];
        if (!file) return;
        var reader = new FileReader();
        reader.onload = function (e) {
            var data;
            try {
                var wb = XLSX.read(e.target.result, { type: 'array' });
                data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
            } catch (err) {
                SJ.Utils.alert('Excel 读取失败：' + (err && err.message ? err.message : err), 'error');
                return;
            }
            if (!data || data.length < 2) { SJ.Utils.alert('Excel 无有效数据', 'warning'); return; }

            var headerIdx = 0;
            for (var hi = 0; hi < Math.min(5, data.length); hi++) {
                if ((data[hi] || []).some(function (c) { return /教材名称|名称|编号/.test(String(c || '')); })) { headerIdx = hi; break; }
            }
            var header = data[headerIdx] || [];
            var idx = { no: -1, name: -1, subject: -1, grade: -1, publisher: -1, price: -1, qty: -1, remark: -1 };
            header.forEach(function (h, i) {
                var s = String(h || '').replace(/[（(].*?[)）]/g, '').replace(/\s/g, '');
                if (/^编号$/.test(s)) idx.no = i;
                else if (/^(教材名称|名称|书名)$/.test(s)) idx.name = i;
                else if (/^(学科|科目)$/.test(s)) idx.subject = i;
                else if (/^(年级|适用年级)$/.test(s)) idx.grade = i;
                else if (/^(出版社|出版单位)$/.test(s)) idx.publisher = i;
                else if (/^(单价|价格|定价)$/.test(s)) idx.price = i;
                else if (/^(期初数量|期初|数量|库存)$/.test(s)) idx.qty = i;
                else if (/^备注$/.test(s)) idx.remark = i;
            });
            if (idx.name < 0) { SJ.Utils.alert('Excel 缺少「教材名称」列，请用「下载模板」按格式填写', 'warning'); return; }

            var list = listOfTerm();
            var byNo = {}, byName = {};
            list.forEach(function (it) {
                if (it.no) byNo[String(it.no).toUpperCase()] = it;
                var k = String(it.name || '').replace(/\s/g, '');
                (byName[k] = byName[k] || []).push(it);
            });

            var errors = [], warnings = [], plan = [], seen = {};
            for (var r = headerIdx + 1; r < data.length; r++) {
                var row = data[r] || [];
                var name = String(row[idx.name] || '').trim();
                var no = idx.no >= 0 ? String(row[idx.no] || '').trim() : '';
                if (!name) continue;
                var priceRaw = idx.price >= 0 ? String(row[idx.price] || '').replace(/[^\d.]/g, '') : '';
                var qtyRaw = idx.qty >= 0 ? String(row[idx.qty] || '').replace(/[^\d\-]/g, '') : '';
                var price = priceRaw === '' ? 0 : Number(priceRaw);
                var qty = qtyRaw === '' ? 0 : Number(qtyRaw);
                if (isNaN(price) || price < 0) { errors.push('第' + (r + 1) + '行：单价「' + row[idx.price] + '」不是有效数字'); continue; }
                if (isNaN(qty) || qty < 0) { errors.push('第' + (r + 1) + '行：期初数量「' + row[idx.qty] + '」不是有效数字'); continue; }
                var key = no ? 'NO:' + no.toUpperCase() : 'NM:' + name.replace(/\s/g, '');
                if (seen[key]) { errors.push('第' + (r + 1) + '行：' + (no ? '编号 ' + no : '教材「' + name + '」') + ' 在文件中重复'); continue; }
                seen[key] = 1;
                var hit = (no && byNo[no.toUpperCase()]) || (byName[name.replace(/\s/g, '')] || [])[0] || null;
                plan.push({
                    hit: hit, no: no, name: name,
                    subject: idx.subject >= 0 ? String(row[idx.subject] || '').trim() : '',
                    grade: idx.grade >= 0 ? String(row[idx.grade] || '').trim() : '',
                    publisher: idx.publisher >= 0 ? String(row[idx.publisher] || '').trim() : '',
                    price: price, qty: qty,
                    remark: idx.remark >= 0 ? String(row[idx.remark] || '').trim() : ''
                });
            }

            if (!plan.length && !errors.length) { SJ.Utils.alert('Excel 里没有可导入的教材行', 'warning'); return; }
            var upd = plan.filter(function (p) { return p.hit; }).length;
            if (upd) warnings.push('有 ' + upd + ' 条与已有教材同名或同编号，确认后更新其学科/年级/出版社/单价/期初数量（出入库流水保留）');

            SJ.Utils.importConfirm({
                title: '导入教材台账',
                summary: '文件共 <b>' + plan.length + '</b> 条教材：新增 <b>' + (plan.length - upd) + '</b>，更新 <b>' + upd + '</b>',
                errors: errors,
                warnings: warnings,
                okText: '确定导入',
                onConfirm: function () {
                    var arr = listOfTerm();
                    plan.forEach(function (p) {
                        if (p.hit) {
                            if (p.subject) p.hit.subject = p.subject;
                            if (p.grade) p.hit.grade = p.grade;
                            if (p.publisher) p.hit.publisher = p.publisher;
                            if (p.price || !p.hit.price) p.hit.price = p.price;
                            p.hit.qty = p.qty;
                            if (p.remark) p.hit.remark = p.remark;
                        } else {
                            arr.push({
                                id: SJ.Utils.genId('TB'), no: p.no || nextNo(arr), name: p.name,
                                subject: p.subject, grade: p.grade, publisher: p.publisher,
                                price: p.price, qty: p.qty, remark: p.remark,
                                flows: [], createdAt: new Date().toISOString()
                            });
                        }
                    });
                    saveTerm(arr);
                    fillSelects();
                    render();
                    return { message: '新增 ' + (plan.length - upd) + ' 条，更新 ' + upd + ' 条教材台账。' };
                }
            });
        };
        reader.readAsArrayBuffer(file);
        this.value = '';
    });

    $(document).on('input', '#tbk-search', function () { state.kw = String($(this).val() || ''); render(); });
    $(document).on('change', '#tbk-filter-subject', function () { state.subject = $(this).val() || ''; render(); });
    $(document).on('change', '#tbk-filter-grade', function () { state.gradeId = $(this).val() || ''; render(); });

    fillSelects();
    render();
    window.__sjReboot = function () { fillSelects(); render(); };
});
