/**
 * ===================================================================
 * subject-management.js  学科管理
 * ===================================================================
 * 全校学科字典：名称 / 分类 / 满分 / 是否计入考试 / 启用 / 排序
 * 写入 sj_subjects（全局配置，不按学期隔离），课程管理、课表、成绩、教学成效均读这份数据
 * 导入规则：学科名称相同 → 更新；没有的 → 新增（Excel 先预览后写入）
 * ===================================================================
 */
SJ.onReady(function () {
    if (!SJ.Auth.guard()) return;
    var $content = Layout.render('subject', { title: '学科管理', breadcrumb: '系统首页 / 教务处 / 学科管理' });
    // 与主系统 subject-management 一致：整页不滚，表格卡片内部滚动 + 表头吸顶
    $content.addClass('is-fill');
    var esc = SJ.Utils.escape;

    var KEY = SJ.KEYS.SUBJECTS;
    var TYPES = ['主科', '副科', '体育', '文艺', '民族', '国语', '外语', '其他'];
    var TYPE_CLASS = { '主科': 'is-main', '副科': 'is-sub', '体育': 'is-sport', '文艺': 'is-art', '民族': 'is-nat', '国语': 'is-lang', '外语': 'is-lang', '其他': 'is-other' };
    // 与 common.js initDefaultData 的默认学科保持一致（仅用于「恢复默认学科」与排序基准）
    var DEFAULT_SUBJECTS = [
        { name: '语文', type: '主科', fullScore: 100, sort: 1 },
        { name: '数学', type: '主科', fullScore: 100, sort: 2 },
        { name: '语言', type: '主科', fullScore: 100, sort: 3 },
        { name: '拼音', type: '主科', fullScore: 100, sort: 4 },
        { name: '道法', type: '副科', fullScore: 100, sort: 5 },
        { name: '科学', type: '副科', fullScore: 100, sort: 6 },
        { name: '体育', type: '体育', fullScore: 100, sort: 7 },
        { name: '文化', type: '其他', fullScore: 100, sort: 8 },
        { name: '音乐', type: '文艺', fullScore: 100, sort: 9 },
        { name: '劳动', type: '其他', fullScore: 100, sort: 10 },
        { name: '历史', type: '副科', fullScore: 100, sort: 11 },
        { name: '地理', type: '副科', fullScore: 100, sort: 12 },
        { name: '物理', type: '副科', fullScore: 100, sort: 13 },
        { name: '化学', type: '副科', fullScore: 100, sort: 14 },
        { name: '舞蹈', type: '文艺', fullScore: 100, sort: 15 },
        { name: '佤语', type: '民族', fullScore: 100, sort: 16 },
        { name: '佤数', type: '民族', fullScore: 100, sort: 17 },
        { name: '缅文', type: '国语', fullScore: 100, sort: 18 },
        { name: '英文', type: '外语', fullScore: 100, sort: 19 },
        { name: '班会', type: '其他', fullScore: 0, sort: 20, noExam: true }
    ];

    var keyword = '';
    var editingId = '';

    function list() {
        return (SJ.Dao.list(KEY) || []).slice().sort(function (a, b) {
            var sa = Number(a.sort) || 999, sb = Number(b.sort) || 999;
            if (sa !== sb) return sa - sb;
            return String(a.name || '').localeCompare(String(b.name || ''), 'zh-CN');
        });
    }
    function save(listArr) { SJ.Dao.save(KEY, listArr); }
    function nextId(arr) {
        var max = 0;
        arr.forEach(function (s) {
            var m = /^SUB(\d+)$/.exec(String(s.id || ''));
            if (m) max = Math.max(max, parseInt(m[1], 10));
        });
        var n = max + 1;
        return 'SUB' + (n < 10 ? '0' + n : n);
    }
    function findByName(arr, name) {
        var k = String(name || '').replace(/\s/g, '');
        return arr.filter(function (s) { return String(s.name || '').replace(/\s/g, '') === k; })[0] || null;
    }

    // ========== 页面骨架 ==========
    $content.html(
        '<div class="panel is-fill">' +
          '<div class="panel-toolbar">' +
            '<div class="search-box">' +
              '<input type="text" class="form-control form-control-sm" id="sm-search" placeholder="🔍 搜索学科名称 / 分类" style="width:220px;">' +
              '<div class="tb-info" id="sm-stats"></div>' +
            '</div>' +
            '<div class="btn-group-action">' +
              '<button class="btn btn-sm btn-outline-secondary" id="sm-template"><i class="bi bi-file-earmark-arrow-down"></i><span>下载模板</span></button>' +
              '<button class="btn btn-sm btn-outline-primary" id="sm-import"><i class="bi bi-upload"></i><span>导入Excel</span></button>' +
              '<button class="btn btn-sm btn-outline-primary" id="sm-export"><i class="bi bi-file-earmark-spreadsheet"></i><span>导出Excel</span></button>' +
              '<button class="btn btn-sm btn-primary" id="sm-add"><i class="bi bi-plus-lg"></i><span>新增学科</span></button>' +
              '<div class="ds-more">' +
                '<button type="button" class="btn btn-sm btn-outline-secondary ds-more-btn" aria-haspopup="true" aria-expanded="false"><i class="bi bi-three-dots"></i><span>更多</span></button>' +
                '<div class="ds-menu">' +
                  '<div class="ds-menu-label">学科维护</div>' +
                  '<button type="button" class="ds-menu-item" id="sm-restore"><i class="bi bi-arrow-counterclockwise"></i><span>恢复默认学科</span></button>' +
                  '<button type="button" class="ds-menu-item" id="sm-enable-all"><i class="bi bi-check2-circle"></i><span>全部启用</span></button>' +
                  '<div class="ds-menu-label">危险操作</div>' +
                  '<button type="button" class="ds-menu-item is-danger" id="sm-clear"><i class="bi bi-trash3"></i><span>清除自定义学科</span></button>' +
                '</div>' +
              '</div>' +
            '</div>' +
          '</div>' +
          '<div class="table-card">' +
            '<table class="data-table table-sm mb-0 sm-table">' +
              '<thead><tr>' +
                '<th style="width:56px;">序号</th>' +
                '<th>学科名称</th>' +
                '<th style="width:110px;">分类</th>' +
                '<th style="width:90px;">满分</th>' +
                '<th style="width:110px;">计入考试</th>' +
                '<th style="width:90px;">状态</th>' +
                '<th class="sm-sort">排序</th>' +
                '<th style="width:140px;">操作</th>' +
              '</tr></thead>' +
              '<tbody id="sm-tbody"></tbody>' +
            '</table>' +
          '</div>' +
        '</div>'
    );

    function badgeOf(type) {
        var t = TYPES.indexOf(type) >= 0 ? type : '其他';
        return '<span class="sm-badge ' + (TYPE_CLASS[t] || 'is-other') + '">' + esc(t) + '</span>';
    }

    function render() {
        var all = list();
        var kw = keyword.replace(/\s/g, '');
        var rows = kw ? all.filter(function (s) {
            return String(s.name || '').indexOf(kw) >= 0 || String(s.type || '').indexOf(kw) >= 0;
        }) : all;

        var on = all.filter(function (s) { return s.enabled !== false; }).length;
        var exam = all.filter(function (s) { return s.enabled !== false && !s.noExam; }).length;
        $('#sm-stats').html('共 <b>' + all.length + '</b> 个学科 · 启用 <b>' + on + '</b> · 计入考试 <b>' + exam + '</b>');
        SJ.Utils.emptyActionGuard(all.length === 0, ['#sm-export'], ['#sm-clear', '#sm-enable-all']);

        if (!rows.length) {
            $('#sm-tbody').html('<tr><td colspan="8" class="empty-tip">' +
                (all.length ? '没有匹配的学科' : '暂无学科，点「恢复默认学科」或「新增学科」开始') + '</td></tr>');
            return;
        }
        var html = '';
        rows.forEach(function (s, i) {
            var off = s.enabled === false;
            html += '<tr data-id="' + esc(s.id) + '"' + (off ? ' class="sm-row-off"' : '') + '>' +
                '<td>' + (i + 1) + '</td>' +
                '<td class="sm-name">' + esc(s.name || '') + (s.noExam ? ' <span class="text-muted" style="font-size:12px;">（不计考试）</span>' : '') + '</td>' +
                '<td>' + badgeOf(s.type) + '</td>' +
                '<td>' + (Number(s.fullScore) || 0) + '</td>' +
                '<td>' + (s.noExam ? '<span class="text-muted">否</span>' : '是') + '</td>' +
                '<td>' + (off ? '<span class="badge badge-danger">停用</span>' : '<span class="badge badge-success">启用</span>') + '</td>' +
                '<td class="sm-sort">' + (Number(s.sort) || '') + '</td>' +
                '<td>' +
                    '<button class="btn btn-outline-primary btn-sm me-1 sm-edit" data-id="' + esc(s.id) + '">编辑</button>' +
                    '<button class="btn btn-outline-secondary btn-sm sm-toggle" data-id="' + esc(s.id) + '">' + (off ? '启用' : '停用') + '</button>' +
                    '<button class="btn btn-outline-danger btn-sm ms-1 sm-del" data-id="' + esc(s.id) + '">删除</button>' +
                '</td>' +
            '</tr>';
        });
        $('#sm-tbody').html(html);
    }

    // ========== 新增 / 编辑 ==========
    function openModal(id) {
        editingId = id || '';
        var s = id ? list().filter(function (x) { return x.id === id; })[0] : null;
        $('#subjectModalTitle').text(s ? '编辑学科' : '新增学科');
        $('#sm-name').val(s ? (s.name || '') : '');
        $('#sm-type').val(s ? (TYPES.indexOf(s.type) >= 0 ? s.type : '其他') : '主科');
        $('#sm-full').val(s ? (Number(s.fullScore) || 0) : 100);
        $('#sm-sort').val(s ? (Number(s.sort) || '') : (list().length + 1));
        $('#sm-enabled').val(s && s.enabled === false ? '0' : '1');
        $('#sm-noexam').prop('checked', !!(s && s.noExam));
        bootstrap.Modal.getOrCreateInstance(document.getElementById('subjectModal')).show();
    }

    $(document).on('click', '#sm-add', function () { openModal(''); });
    $(document).on('click', '.sm-edit', function () { openModal(String($(this).data('id'))); });

    $(document).on('click', '#sm-save', function () {
        var name = String($('#sm-name').val() || '').trim();
        if (!name) { SJ.Utils.alert('请填写学科名称', 'warning'); return; }
        var all = list();
        var dup = findByName(all, name);
        if (dup && dup.id !== editingId) { SJ.Utils.alert('学科「' + name + '」已存在，请换个名称', 'warning'); return; }
        var rec = {
            name: name,
            type: $('#sm-type').val() || '其他',
            fullScore: Number($('#sm-full').val()) || 0,
            sort: Number($('#sm-sort').val()) || (all.length + 1),
            enabled: $('#sm-enabled').val() !== '0'
        };
        if ($('#sm-noexam').is(':checked')) rec.noExam = true;

        if (editingId) {
            var hit = all.filter(function (x) { return x.id === editingId; })[0];
            if (hit) Object.keys(rec).forEach(function (k) { hit[k] = rec[k]; });
            if (!rec.noExam && hit) delete hit.noExam;
        } else {
            rec.id = nextId(all);
            rec.enabled = rec.enabled !== false;
            all.push(rec);
        }
        save(all);
        bootstrap.Modal.getInstance(document.getElementById('subjectModal')).hide();
        render();
        SJ.Utils.alert(editingId ? '已保存学科「' + name + '」' : '已新增学科「' + name + '」', 'success');
    });

    $(document).on('click', '.sm-toggle', function () {
        var id = String($(this).data('id'));
        var all = list();
        var s = all.filter(function (x) { return x.id === id; })[0];
        if (!s) return;
        s.enabled = s.enabled === false;
        save(all);
        render();
    });

    $(document).on('click', '.sm-del', function () {
        var id = String($(this).data('id'));
        var all = list();
        var s = all.filter(function (x) { return x.id === id; })[0];
        if (!s) return;
        if (SJ.AdminGuard && typeof SJ.AdminGuard.pass === 'function'
            && !SJ.AdminGuard.pass('删除学科', this, 'click')) return;
        // 已被课程/课表/成绩引用的学科不允许直接删除，避免产生孤立的学科名
        var used = usedSubjectNames();
        if (used[s.name]) {
            SJ.Utils.alert('学科「' + s.name + '」已被课程/课表/成绩数据引用，不能删除。\n如不再使用，可改为「停用」。', 'warning');
            return;
        }
        SJ.Utils.confirm('确定删除学科「' + s.name + '」吗？删除后不可恢复。', function () {
            save(all.filter(function (x) { return x.id !== id; }));
            render();
            SJ.Utils.alert('已删除学科「' + s.name + '」', 'success');
        });
    });

    // 已被引用的学科名（课程、课表、成绩都按名称或 id 引用）
    function usedSubjectNames() {
        var used = {};
        var nameById = {};
        (SJ.Dao.list(KEY) || []).forEach(function (s) { nameById[s.id] = s.name; });
        ['COURSES', 'SCHEDULE_TIMETABLE', 'SCORES'].forEach(function (k) {
            (SJ.Dao.list(SJ.KEYS[k]) || []).forEach(function (r) {
                if (!r) return;
                if (r.subjectName) used[r.subjectName] = 1;
                if (r.subject) used[r.subject] = 1;
                if (r.subjectId && nameById[r.subjectId]) used[nameById[r.subjectId]] = 1;
            });
        });
        return used;
    }

    // ========== 更多菜单 ==========
    $(document).on('click', '#sm-restore', function () {
        var all = list();
        var added = 0;
        DEFAULT_SUBJECTS.forEach(function (d) {
            if (findByName(all, d.name)) return;
            var rec = { id: nextId(all), name: d.name, type: d.type, fullScore: d.fullScore, sort: d.sort, enabled: true };
            if (d.noExam) rec.noExam = true;
            all.push(rec);
            added++;
        });
        if (!added) { SJ.Utils.alert('默认学科已全部存在，无需恢复', 'info'); return; }
        save(all);
        render();
        SJ.Utils.alert('已补回 ' + added + ' 个默认学科', 'success');
    });

    $(document).on('click', '#sm-enable-all', function () {
        var all = list();
        var off = all.filter(function (s) { return s.enabled === false; }).length;
        if (!off) { SJ.Utils.alert('所有学科都已是启用状态', 'info'); return; }
        SJ.Utils.confirm('确定把 ' + off + ' 个停用学科全部启用吗？', function () {
            all.forEach(function (s) { s.enabled = true; });
            save(all);
            render();
            SJ.Utils.alert('已启用 ' + off + ' 个学科', 'success');
        });
    });

    $(document).on('click', '#sm-clear', function () {
        var all = list();
        var custom = all.filter(function (s) {
            return !DEFAULT_SUBJECTS.some(function (d) { return d.name === s.name; });
        });
        if (!custom.length) { SJ.Utils.alert('没有自定义学科可清除', 'info'); return; }
        if (SJ.AdminGuard && typeof SJ.AdminGuard.pass === 'function'
            && !SJ.AdminGuard.pass('清除自定义学科', this, 'click')) return;
        var used = usedSubjectNames();
        var blocked = custom.filter(function (s) { return used[s.name]; });
        SJ.Utils.confirm('将删除 ' + (custom.length - blocked.length) + ' 个自定义学科' +
            (blocked.length ? '（另有 ' + blocked.length + ' 个已被课程/成绩引用，会保留）' : '') + '。\n此操作不可恢复！', function () {
            var keep = all.filter(function (s) {
                if (blocked.indexOf(s) >= 0) return true;
                return !custom.some(function (c) { return c.id === s.id; });
            });
            save(keep);
            render();
            SJ.Utils.alert('已清除 ' + (custom.length - blocked.length) + ' 个自定义学科', 'success');
        });
    });

    // ========== 导入 / 导出 ==========
    var HEADERS = ['序号', '学科名称', '分类', '满分', '是否计入考试', '状态', '排序'];
    var COLS = HEADERS.length;

    function exportSheet(isTemplate) {
        if (!window.XLSX || !window.ExcelExport) { SJ.Utils.alert('导出组件未加载，请刷新页面后重试', 'warning'); return; }
        var all = list();
        if (!isTemplate && !all.length) { SJ.Utils.alert('暂无可导出的学科数据', 'warning'); return; }
        var term = SJ.Utils.getCurrentTerm() || '';
        var rows = all.map(function (s, i) {
            return [i + 1, s.name || '', s.type || '', Number(s.fullScore) || 0,
                s.noExam ? '否' : '是', s.enabled === false ? '停用' : '启用', Number(s.sort) || ''];
        });
        if (isTemplate) {
            rows = [];
            for (var i = 0; i < 20; i++) rows.push([i + 1, '', '', '', '', '', '']);
        }
        var aoa = [[ExcelExport.buildExportTitle(term, '学科设置表')], HEADERS.slice()].concat(rows);
        var ws = XLSX.utils.aoa_to_sheet(aoa);
        var merges = [{ s: { r: 0, c: 0 }, e: { r: 0, c: COLS - 1 } }];
        if (!isTemplate) {
            var foot = ExcelExport.appendFooterRows(aoa, COLS, (SJ.SCHOOL && SJ.SCHOOL.nameCN) || '');
            merges = merges.concat(foot.merges);
        }
        ws['!merges'] = merges;
        ws['!cols'] = ExcelExport.autoColWidths(aoa, 1, aoa.length);
        ExcelExport.applyStandardSheetStyle(ws, COLS, aoa.length, { hasFooter: !isTemplate, leftAlignCols: [1] });
        var wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '学科设置');
        ExcelExport.saveWorkbook(wb, ExcelExport.makeFileName(term, '学科设置表', isTemplate ? '模板' : '导出'));
        if (!isTemplate) SJ.Utils.alert('导出成功', 'success');
    }
    $(document).on('click', '#sm-export', function () { exportSheet(false); });
    $(document).on('click', '#sm-template', function () { exportSheet(true); });

    var $file = $('<input type="file" id="sm-import-file" accept=".xlsx,.xls" style="display:none;">');
    $('body').append($file);
    $(document).on('click', '#sm-import', function () { $('#sm-import-file').click(); });

    $(document).on('change', '#sm-import-file', function () {
        var file = this.files && this.files[0];
        if (!file) return;
        var reader = new FileReader();
        reader.onload = function (e) {
            var wb, data;
            try {
                wb = XLSX.read(e.target.result, { type: 'array' });
                data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
            } catch (err) {
                SJ.Utils.alert('Excel 读取失败：' + (err && err.message ? err.message : err), 'error');
                return;
            }
            if (!data || data.length < 2) { SJ.Utils.alert('Excel 无有效数据', 'warning'); return; }

            // 表头行：前 5 行里找含「学科」的那一行
            var headerIdx = 0;
            for (var hi = 0; hi < Math.min(5, data.length); hi++) {
                if ((data[hi] || []).some(function (c) { return /学科/.test(String(c || '')); })) { headerIdx = hi; break; }
            }
            var header = data[headerIdx] || [];
            var idx = { name: -1, type: -1, full: -1, exam: -1, enabled: -1, sort: -1 };
            header.forEach(function (h, i) {
                var s = String(h || '').replace(/[（(].*?[)）]/g, '').replace(/\s/g, '');
                if (/^(学科名称|学科|科目|名称)$/.test(s)) idx.name = i;
                else if (/分类|类别|类型/.test(s)) idx.type = i;
                else if (/满分|分值/.test(s)) idx.full = i;
                else if (/计入考试|是否考试|考试/.test(s)) idx.exam = i;
                else if (/状态|启用/.test(s)) idx.enabled = i;
                else if (/排序|序号/.test(s)) idx.sort = i;
            });
            if (idx.name < 0) { SJ.Utils.alert('Excel 缺少「学科名称」列，请先用「下载模板」按格式填写', 'warning'); return; }
            if (idx.sort === idx.name) idx.sort = -1;

            var all = list();
            var errors = [], warnings = [], plan = [], seen = {};
            for (var r = headerIdx + 1; r < data.length; r++) {
                var row = data[r] || [];
                var name = String(row[idx.name] || '').trim();
                if (!name) continue;
                if (seen[name]) { errors.push('第' + (r + 1) + '行：学科「' + name + '」在文件中重复'); continue; }
                seen[name] = 1;
                var type = idx.type >= 0 ? String(row[idx.type] || '').trim() : '';
                if (type && TYPES.indexOf(type) < 0) {
                    errors.push('第' + (r + 1) + '行：分类「' + type + '」不是有效分类（' + TYPES.join('/') + '）');
                    continue;
                }
                var fullRaw = idx.full >= 0 ? String(row[idx.full] || '').replace(/[^\d.]/g, '') : '';
                var full = fullRaw === '' ? 100 : Number(fullRaw);
                if (isNaN(full) || full < 0) { errors.push('第' + (r + 1) + '行：满分「' + row[idx.full] + '」不是有效数字'); continue; }
                var examRaw = idx.exam >= 0 ? String(row[idx.exam] || '').trim() : '';
                var noExam = /^(否|不计|不考|no|false|0)$/i.test(examRaw);
                var enRaw = idx.enabled >= 0 ? String(row[idx.enabled] || '').trim() : '';
                var enabled = !/^(停用|禁用|否|0|false)$/i.test(enRaw);
                var sortRaw = idx.sort >= 0 ? String(row[idx.sort] || '').replace(/[^\d]/g, '') : '';

                var cur = findByName(all, name);
                plan.push({
                    id: cur ? cur.id : '',
                    name: name,
                    type: type || (cur && cur.type) || '其他',
                    fullScore: fullRaw === '' && cur ? (Number(cur.fullScore) || 0) : full,
                    sort: sortRaw === '' ? ((cur && Number(cur.sort)) || all.length + plan.length + 1) : Number(sortRaw),
                    enabled: enRaw === '' && cur ? (cur.enabled !== false) : enabled,
                    noExam: examRaw === '' && cur ? !!cur.noExam : noExam,
                    isNew: !cur
                });
            }

            if (!plan.length && !errors.length) { SJ.Utils.alert('Excel 里没有可导入的学科行', 'warning'); return; }
            var newCount = plan.filter(function (p) { return p.isNew; }).length;
            var updCount = plan.length - newCount;
            if (updCount) warnings.push('有 ' + updCount + ' 个学科与系统中同名，确认后按文件内容更新（满分 / 分类 / 状态 / 排序）');

            SJ.Utils.importConfirm({
                title: '导入学科设置',
                summary: '文件共 <b>' + plan.length + '</b> 行有效数据：待新增 <b>' + newCount + '</b> 个，更新 <b>' + updCount + '</b> 个',
                errors: errors,
                warnings: warnings,
                okText: '确定导入',
                onConfirm: function () {
                    var arr = list();
                    plan.forEach(function (p) {
                        var target = p.id ? arr.filter(function (x) { return x.id === p.id; })[0] : null;
                        if (!target) {
                            target = { id: nextId(arr) };
                            arr.push(target);
                        }
                        target.name = p.name;
                        target.type = p.type;
                        target.fullScore = p.fullScore;
                        target.sort = p.sort;
                        target.enabled = p.enabled;
                        if (p.noExam) target.noExam = true; else delete target.noExam;
                    });
                    save(arr);
                    render();
                    return { message: '新增 ' + newCount + ' 个学科，更新 ' + updCount + ' 个学科。' };
                }
            });
        };
        reader.readAsArrayBuffer(file);
        this.value = '';
    });

    $(document).on('input', '#sm-search', function () {
        keyword = String($(this).val() || '').trim();
        render();
    });

    render();
    window.__sjReboot = function () { render(); };
});
