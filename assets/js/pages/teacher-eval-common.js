/**
 * ===================================================================
 * teacher-eval-common.js  「教学常规」「教学成效」共用评分页
 * ===================================================================
 * 两页的差别只有「考核类别」：教学常规 / 教学成效
 * 维度取自 sj_teacher_eval_items（与政教处同一套 100 分考核体系）：
 *   教学常规 25 分 = 备课教案 10 + 作业布置批改 8 + 同步指导同步度 7
 *   教学成效 25 分 = 学情达成情况 10 + 学生进步转化 8 + 学科培优成果 7
 * 评分写在 sj_teacher_eval_records：
 *   { id, term, roundId, teacherId, scores:{维度id:分}, sectionKey, evaluator, week:0, remark }
 * 每个学期每个类别自动建一个检查批次（轮次），避免和值周评分混在一起
 * ===================================================================
 */
(function (g) {
    'use strict';
    var SJ = g.SJ;
    if (!SJ) return;

    function esc(s) { return SJ.Utils.escape(String(s == null ? '' : s)); }

    function levelOf(rate) {
        if (rate >= 90) return { text: '优秀', cls: 'te-lv-high' };
        if (rate >= 75) return { text: '良好', cls: 'te-lv-mid' };
        if (rate >= 60) return { text: '合格', cls: 'te-lv-pass' };
        return { text: '不合格', cls: 'te-lv-low' };
    }

    function mount(opt) {
        // opt: { key:'routine'|'effect', title, category, navKey, breadcrumb, intro }
        if (!SJ.Auth.guard()) return;
        var $content = Layout.render(opt.navKey, { title: opt.title, breadcrumb: opt.breadcrumb });
        // 与主系统教学常规/成效页一致：内容区整页不滚，表格卡片内部滚动 + 表头吸顶
        $content.addClass('is-fill');
        var term = SJ.Utils.getCurrentTerm();

        var items = (SJ.Dao.list(SJ.KEYS.TEACHER_EVAL_ITEMS) || []).filter(function (it) {
            return it && it.category === opt.category;
        });
        // 维度顺序：按历史口径固定（同分时按名称稳定排序）
        var ORDER = {
            '教学常规': ['备课教案', '作业布置批改', '同步指导同步度'],
            '教学成效': ['学情达成情况', '学生进步转化', '学科培优成果']
        }[opt.category] || [];
        items.sort(function (a, b) {
            var ia = ORDER.indexOf(a.name), ib = ORDER.indexOf(b.name);
            ia = ia < 0 ? 99 : ia; ib = ib < 0 ? 99 : ib;
            if (ia !== ib) return ia - ib;
            return String(a.name).localeCompare(String(b.name), 'zh-CN');
        });

        var teachers = (SJ.Dao.listTeachersForEval ? SJ.Dao.listTeachersForEval(term) : [])
            .filter(function (t) { return t && t.term === term && !t.resign; });

        var fullScore = items.reduce(function (s, it) { return s + (Number(it.maxScore) || 0); }, 0) || 1;

        // ===== 检查批次（每学期每类别一个） =====
        var round = ensureRound();
        function ensureRound() {
            var rounds = SJ.Dao.list(SJ.KEYS.TEACHER_EVAL_ROUNDS) || [];
            var name = opt.title + '评分';
            var hit = rounds.filter(function (r) {
                return r && SJ.Utils.normTerm(r.term) === SJ.Utils.normTerm(term) && r.name === name;
            })[0];
            if (hit) return hit;
            var rec = {
                id: SJ.Utils.genId('TR'), term: term, name: name,
                roundNo: 1, date: SJ.Utils.today(), status: 'active'
            };
            rounds.push(rec);
            SJ.Dao.save(SJ.KEYS.TEACHER_EVAL_ROUNDS, rounds);
            return rec;
        }

        function recordsMap() {
            var map = {};
            (SJ.Dao.listByTerm(SJ.KEYS.TEACHER_EVAL_RECORDS, term) || []).forEach(function (r) {
                if (!r || r.sectionKey !== opt.key) return;
                map[r.teacherId] = r;
            });
            return map;
        }

        // ===== 页面骨架 =====
        var headCols = items.map(function (it) {
            return '<th style="width:' + (80 + String(it.name).length * 6) + 'px;">' + esc(it.name) +
                '<div class="te-max">' + (Number(it.maxScore) || 0) + ' 分</div></th>';
        }).join('');

        $content.html(
            '<div class="panel is-fill">' +
              '<div class="panel-toolbar">' +
                '<div class="search-box">' +
                  '<input type="text" class="form-control form-control-sm" id="te-search" placeholder="🔍 教师姓名 / 工号" style="width:200px;">' +
                  '<div class="tb-info" id="te-stats"></div>' +
                '</div>' +
                '<div class="btn-group-action">' +
                  '<button class="btn btn-sm btn-outline-secondary" id="te-template"><i class="bi bi-file-earmark-arrow-down"></i><span>下载模板</span></button>' +
                  '<button class="btn btn-sm btn-outline-primary" id="te-import"><i class="bi bi-upload"></i><span>导入Excel</span></button>' +
                  '<button class="btn btn-sm btn-outline-primary" id="te-export"><i class="bi bi-file-earmark-spreadsheet"></i><span>导出Excel</span></button>' +
                  '<button class="btn btn-sm btn-primary" id="te-save"><i class="bi bi-check2"></i><span>保存评分</span></button>' +
                  '<div class="ds-more">' +
                    '<button type="button" class="btn btn-sm btn-outline-secondary ds-more-btn" aria-haspopup="true" aria-expanded="false"><i class="bi bi-three-dots"></i><span>更多</span></button>' +
                    '<div class="ds-menu">' +
                      '<div class="ds-menu-label">批量</div>' +
                      '<button type="button" class="ds-menu-item" id="te-fill-full"><i class="bi bi-stars"></i><span>未评分教师按满分填入</span></button>' +
                      '<button type="button" class="ds-menu-item" id="te-clear-input"><i class="bi bi-eraser"></i><span>清空本页填写</span></button>' +
                      '<div class="ds-menu-label">危险操作</div>' +
                      '<button type="button" class="ds-menu-item is-danger" id="te-clear"><i class="bi bi-trash3"></i><span>清除本学期评分</span></button>' +
                    '</div>' +
                  '</div>' +
                '</div>' +
              '</div>' +
              '<div class="table-card">' +
                '<table class="data-table table-sm mb-0 te-table">' +
                  '<thead><tr>' +
                    '<th style="width:52px;">序号</th>' +
                    '<th style="width:200px;">教师</th>' +
                    '<th style="width:110px;">工号</th>' +
                    headCols +
                    '<th style="width:80px;">合计</th>' +
                    '<th style="width:90px;">得分率</th>' +
                    '<th style="width:80px;">等级</th>' +
                    '<th style="width:150px;">备注</th>' +
                  '</tr></thead>' +
                  '<tbody id="te-tbody"></tbody>' +
                '</table>' +
              '</div>' +
              '<div class="te-foot">' +
                '<span id="te-dirty" class="te-dirty">已修改 0 项</span>' +
                '<span class="text-muted" style="font-size:12px;">分数填写后点右上角「保存评分」；留空表示该项未评（按 0 分计）</span>' +
              '</div>' +
            '</div>'
        );

        var keyword = '';
        var dirty = 0;

        function visibleTeachers() {
            var kw = keyword.replace(/\s/g, '');
            var list = teachers.slice();
            if (kw) {
                list = list.filter(function (t) {
                    return String(t.name || '').indexOf(kw) >= 0 || String(t.teacherNo || '').toUpperCase().indexOf(kw.toUpperCase()) >= 0;
                });
            }
            return list.sort(function (a, b) {
                var ra = SJ.Utils.staffRank ? SJ.Utils.staffRank(a) : 0;
                var rb = SJ.Utils.staffRank ? SJ.Utils.staffRank(b) : 0;
                if (ra !== rb) return ra - rb;
                return String(a.name || '').localeCompare(String(b.name || ''), 'zh-CN');
            });
        }

        function totalOf(scores) {
            var s = 0;
            items.forEach(function (it) {
                var v = Number(scores && scores[it.id]);
                if (!isNaN(v)) s += v;
            });
            return Math.round(s * 100) / 100;
        }

        function render() {
            var recs = recordsMap();
            var list = visibleTeachers();
            var done = 0;
            list.forEach(function (t) { if (recs[t.id]) done++; });
            var allDone = teachers.filter(function (t) { return recs[t.id]; }).length;
            $('#te-stats').html('本学期教师 <b>' + teachers.length + '</b> 人 · 已评 <b>' + allDone + '</b> 人');

            if (!teachers.length) {
                $('#te-tbody').html('<tr><td colspan="' + (5 + items.length) + '" class="empty-tip">本学期没有可参加考核的教师，请先在【教职工名册】导入</td></tr>');
                SJ.Utils.emptyActionGuard(true, ['#te-export'], ['#te-clear']);
                return;
            }
            if (!list.length) {
                $('#te-tbody').html('<tr><td colspan="' + (5 + items.length) + '" class="empty-tip">没有匹配的教师</td></tr>');
                return;
            }
            SJ.Utils.emptyActionGuard(false, ['#te-export'], ['#te-clear']);

            var html = '';
            list.forEach(function (t, i) {
                var rec = recs[t.id];
                var scores = (rec && rec.scores) || {};
                var total = totalOf(scores);
                var rate = Math.round(total / fullScore * 1000) / 10;
                var lv = levelOf(rate);
                var cat = SJ.Utils.staffCatName ? SJ.Utils.staffCatName(t) : '';
                html += '<tr data-tid="' + esc(t.id) + '">' +
                    '<td>' + (i + 1) + '</td>' +
                    '<td><div class="te-name">' + esc(t.name || '') + '</div><div class="te-post">' + esc([SJ.Utils.positionText ? SJ.Utils.positionText(t) : '', cat].filter(Boolean).join(' · ')) + '</div></td>' +
                    '<td class="te-mono">' + esc(t.teacherNo || '') + '</td>' +
                    items.map(function (it) {
                        var v = scores[it.id];
                        return '<td><input type="number" class="form-control form-control-sm te-input" data-item="' + esc(it.id) + '"' +
                            ' min="0" max="' + (Number(it.maxScore) || 0) + '" step="0.5" value="' + (v === undefined || v === null ? '' : esc(v)) + '"' +
                            ' placeholder="0-' + (Number(it.maxScore) || 0) + '"></td>';
                    }).join('') +
                    '<td class="te-total te-mono">' + (total || '—') + '</td>' +
                    '<td class="te-rate">' + (total ? rate + '%' : '—') + '</td>' +
                    '<td class="' + lv.cls + '">' + (total ? lv.text : '—') + '</td>' +
                    '<td><input type="text" class="form-control form-control-sm te-remark" maxlength="40" value="' + esc((rec && rec.remark) || '') + '" placeholder="选填"></td>' +
                '</tr>';
            });
            $('#te-tbody').html(html);
            dirty = 0;
            updateDirty();
        }

        function updateDirty() {
            $('#te-dirty').text('已修改 ' + dirty + ' 项').toggleClass('is-on', dirty > 0);
        }

        function recalcRow($tr) {
            var scores = {};
            $tr.find('input.te-input').each(function () {
                var id = String($(this).data('item'));
                var v = $(this).val();
                if (v !== '') scores[id] = Number(v);
            });
            var total = totalOf(scores);
            var rate = Math.round(total / fullScore * 1000) / 10;
            var lv = levelOf(rate);
            $tr.find('.te-total').text(total || '—');
            $tr.find('.te-rate').text(total ? rate + '%' : '—');
            var $lv = $tr.find('td').eq(3 + items.length + 2);
            $lv.text(total ? lv.text : '—').attr('class', lv.cls);
        }

        $(document).on('input', '.te-input', function () {
            dirty++;
            updateDirty();
            recalcRow($(this).closest('tr'));
        });
        $(document).on('input', '.te-remark', function () { dirty++; updateDirty(); });
        $(document).on('input', '#te-search', function () { keyword = String($(this).val() || ''); render(); });

        // ===== 保存 =====
        $(document).on('click', '#te-save', function () {
            var all = SJ.Dao.list(SJ.KEYS.TEACHER_EVAL_RECORDS) || [];
            var nt = SJ.Utils.normTerm(term);
            var written = 0, bad = [];
            $('#te-tbody tr[data-tid]').each(function () {
                var $tr = $(this);
                var tid = String($tr.data('tid'));
                var scores = {}, any = false, invalid = [];
                $tr.find('input.te-input').each(function () {
                    var id = String($(this).data('item'));
                    var raw = $(this).val();
                    if (raw === '') return;
                    var v = Number(raw);
                    var max = Number($(this).attr('max'));
                    if (isNaN(v) || v < 0 || v > max) { invalid.push(v); return; }
                    scores[id] = Math.round(v * 100) / 100;
                    any = true;
                });
                if (invalid.length) { bad.push($tr.find('.te-name').text() + '（' + invalid.join('、') + '）'); return; }
                var remark = String($tr.find('.te-remark').val() || '').trim();

                var hit = null;
                for (var i = 0; i < all.length; i++) {
                    var r = all[i];
                    if (r && r.teacherId === tid && r.sectionKey === opt.key && SJ.Utils.normTerm(r.term) === nt) { hit = r; break; }
                }
                if (!any && !remark) {
                    if (hit) { all.splice(all.indexOf(hit), 1); written++; }
                    return;
                }
                if (!hit) {
                    hit = {
                        id: SJ.Utils.genId('TR'), term: term, roundId: round.id, teacherId: tid,
                        scores: {}, sectionKey: opt.key, evaluator: (SJ.Auth.currentUser() || {}).username || '',
                        week: 0, remark: ''
                    };
                    all.push(hit);
                }
                hit.scores = scores;
                hit.remark = remark;
                hit.roundId = round.id;
                hit.updatedAt = new Date().toISOString();
                written++;
            });
            if (bad.length) {
                SJ.Utils.alert('以下分数超出维度满分，未保存：\n' + bad.slice(0, 10).join('\n'), 'warning');
                return;
            }
            SJ.Dao.save(SJ.KEYS.TEACHER_EVAL_RECORDS, all);
            render();
            SJ.Utils.alert('已保存 ' + written + ' 位教师的' + opt.title + '评分', 'success');
        });

        $(document).on('click', '#te-fill-full', function () {
            if (!items.length) { SJ.Utils.alert('没有可用的考核维度，请先在主系统核对考核维度配置', 'warning'); return; }
            SJ.Utils.confirm('把本页所有「未评分」教师的各项按满分填入吗？已填过的分数不会变。', function () {
                $('#te-tbody tr[data-tid]').each(function () {
                    var $tr = $(this);
                    var empty = $tr.find('input.te-input').filter(function () { return $(this).val() === ''; });
                    if (!empty.length) return;
                    $tr.find('input.te-input').each(function () {
                        if ($(this).val() === '') $(this).val($(this).attr('max'));
                    });
                    recalcRow($tr);
                });
                dirty++;
                updateDirty();
                SJ.Utils.alert('已按满分填入，记得点「保存评分」', 'info');
            });
        });

        $(document).on('click', '#te-clear-input', function () {
            $('#te-tbody input.te-input, #te-tbody input.te-remark').val('');
            dirty = 0;
            updateDirty();
            $('#te-tbody tr[data-tid]').each(function () { recalcRow($(this)); });
            SJ.Utils.alert('已清空本页填写内容（未保存前不影响库里的数据）', 'info');
        });

        $(document).on('click', '#te-clear', function () {
            var all = SJ.Dao.list(SJ.KEYS.TEACHER_EVAL_RECORDS) || [];
            var nt = SJ.Utils.normTerm(term);
            var mine = all.filter(function (r) { return r && r.sectionKey === opt.key && SJ.Utils.normTerm(r.term) === nt; });
            if (!mine.length) { SJ.Utils.alert('本学期还没有' + opt.title + '评分数据', 'info'); return; }
            if (SJ.AdminGuard && typeof SJ.AdminGuard.pass === 'function'
                && !SJ.AdminGuard.pass('清除' + opt.title + '评分', this, 'click')) return;
            SJ.Utils.confirm('确定清除 ' + term + ' 的 ' + mine.length + ' 条' + opt.title + '评分吗？\n其他学期、其他类别（德育/师德等）的评分不受影响，此操作不可恢复！', function () {
                SJ.Dao.save(SJ.KEYS.TEACHER_EVAL_RECORDS, all.filter(function (r) { return mine.indexOf(r) < 0; }));
                render();
                SJ.Utils.alert('已清除 ' + mine.length + ' 条评分', 'success');
            });
        });

        // ===== 导出 / 模板 =====
        var HEADERS = ['序号', '教师姓名', '工号'].concat(items.map(function (it) { return it.name; }))
            .concat(['合计', '得分率(%)', '等级', '备注']);
        var COLS = HEADERS.length;

        function rowsOf(list) {
            var recs = recordsMap();
            return list.map(function (t, i) {
                var rec = recs[t.id] || {};
                var scores = rec.scores || {};
                var total = totalOf(scores);
                var rate = Math.round(total / fullScore * 1000) / 10;
                var row = [i + 1, t.name || '', t.teacherNo || ''];
                items.forEach(function (it) {
                    var v = scores[it.id];
                    row.push(v === undefined || v === null ? '' : v);
                });
                row.push(total || '', total ? rate : '', total ? levelOf(rate).text : '', rec.remark || '');
                return row;
            });
        }

        $(document).on('click', '#te-export', function () {
            if (!window.XLSX || !window.ExcelExport) { SJ.Utils.alert('导出组件未加载，请刷新页面后重试', 'warning'); return; }
            var list = visibleTeachers();
            if (!list.length) { SJ.Utils.alert('没有可导出的教师', 'warning'); return; }
            var aoa = [[ExcelExport.buildExportTitle(term, opt.title + '评分表')], HEADERS.slice()].concat(rowsOf(list));
            var ws = XLSX.utils.aoa_to_sheet(aoa);
            var sumRow = aoa.length;
            var sumArr = new Array(COLS).fill('');
            sumArr[0] = '合计';
            var recs = recordsMap();
            items.forEach(function (it, ci) {
                var s = 0;
                list.forEach(function (t) {
                    var v = Number((recs[t.id] || {}).scores && (recs[t.id] || {}).scores[it.id]);
                    if (!isNaN(v)) s += v;
                });
                sumArr[3 + ci] = Math.round(s * 100) / 100;
            });
            aoa.push(sumArr);
            var foot = ExcelExport.appendFooterRows(aoa, COLS, (SJ.SCHOOL && SJ.SCHOOL.nameCN) || '');
            ws = XLSX.utils.aoa_to_sheet(aoa);
            ws['!merges'] = [
                { s: { r: 0, c: 0 }, e: { r: 0, c: COLS - 1 } },
                { s: { r: sumRow, c: 0 }, e: { r: sumRow, c: 2 } }
            ].concat(foot.merges);
            ws['!cols'] = ExcelExport.autoColWidths(aoa, 1, aoa.length);
            ExcelExport.applyStandardSheetStyle(ws, COLS, aoa.length, { sumRow: sumRow, sumLabelEnd: 2, leftAlignCols: [1] });
            var wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, opt.title);
            ExcelExport.saveWorkbook(wb, ExcelExport.makeFileName(term, opt.title + '评分表', '导出'));
            SJ.Utils.alert('导出成功', 'success');
        });

        $(document).on('click', '#te-template', function () {
            if (!window.XLSX || !window.ExcelExport) { SJ.Utils.alert('导出组件未加载，请刷新页面后重试', 'warning'); return; }
            var aoa = [[ExcelExport.buildExportTitle(term, opt.title + '评分导入模板')], HEADERS.slice()];
            for (var i = 0; i < 25; i++) aoa.push([i + 1, '', '', ].concat(items.map(function () { return ''; })).concat(['', '', '', '']));
            var ws = XLSX.utils.aoa_to_sheet(aoa);
            ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: COLS - 1 } }];
            ws['!cols'] = ExcelExport.autoColWidths(aoa, 1, aoa.length);
            ExcelExport.applyStandardSheetStyle(ws, COLS, aoa.length, { hasFooter: false, leftAlignCols: [1] });
            var wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, opt.title);
            ExcelExport.saveWorkbook(wb, ExcelExport.makeFileName(term, opt.title + '评分导入模板', '模板'));
        });

        // ===== 导入 =====
        var $file = $('<input type="file" id="te-import-file" accept=".xlsx,.xls" style="display:none;">');
        $('body').append($file);
        $(document).on('click', '#te-import', function () { $('#te-import-file').click(); });

        $(document).on('change', '#te-import-file', function () {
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
                    if ((data[hi] || []).some(function (c) { return /姓名/.test(String(c || '')); })) { headerIdx = hi; break; }
                }
                var header = data[headerIdx] || [];
                var colOf = {}, nameCol = -1, noCol = -1, remarkCol = -1;
                header.forEach(function (h, i) {
                    var s = String(h || '').replace(/[（(].*?[)）]/g, '').replace(/\s/g, '');
                    if (/^(教师姓名|姓名)$/.test(s)) nameCol = i;
                    else if (/^(工号|教师工号)$/.test(s)) noCol = i;
                    else if (/^备注$/.test(s)) remarkCol = i;
                    items.forEach(function (it) {
                        if (s === String(it.name).replace(/\s/g, '')) colOf[it.id] = i;
                    });
                });
                if (nameCol < 0 && noCol < 0) { SJ.Utils.alert('Excel 缺少「教师姓名」或「工号」列', 'warning'); return; }
                if (!Object.keys(colOf).length) {
                    SJ.Utils.alert('Excel 缺少评分列（' + items.map(function (it) { return it.name; }).join(' / ') + '），请用「下载模板」填写', 'warning');
                    return;
                }

                var byNo = {}, byName = {};
                teachers.forEach(function (t) {
                    if (t.teacherNo) byNo[String(t.teacherNo).toUpperCase()] = t;
                    var k = String(t.name || '').replace(/\s/g, '');
                    (byName[k] = byName[k] || []).push(t);
                });

                var errors = [], warnings = [], plan = [];
                for (var r = headerIdx + 1; r < data.length; r++) {
                    var row = data[r] || [];
                    var nm = nameCol >= 0 ? String(row[nameCol] || '').trim() : '';
                    var no = noCol >= 0 ? String(row[noCol] || '').trim() : '';
                    if (!nm && !no) continue;
                    var t = no ? byNo[no.toUpperCase()] : null;
                    if (!t && nm) {
                        var cand = byName[nm.replace(/\s/g, '')] || [];
                        if (cand.length === 1) t = cand[0];
                        else if (cand.length > 1) { errors.push('第' + (r + 1) + '行：教师「' + nm + '」重名，请填工号'); continue; }
                    }
                    if (!t) { errors.push('第' + (r + 1) + '行：找不到教师「' + (no || nm) + '」'); continue; }
                    var scores = {}, bad = false;
                    items.forEach(function (it) {
                        var ci = colOf[it.id];
                        if (ci === undefined) return;
                        var raw = String(row[ci] === undefined ? '' : row[ci]).replace(/[^\d.]/g, '');
                        if (raw === '') return;
                        var v = Number(raw);
                        if (isNaN(v) || v < 0 || v > (Number(it.maxScore) || 0)) {
                            errors.push('第' + (r + 1) + '行：' + t.name + ' 的「' + it.name + '」应为 0-' + (Number(it.maxScore) || 0));
                            bad = true;
                            return;
                        }
                        scores[it.id] = Math.round(v * 100) / 100;
                    });
                    if (bad) continue;
                    plan.push({ teacher: t, scores: scores, remark: remarkCol >= 0 ? String(row[remarkCol] || '').trim() : '' });
                }

                if (!plan.length && !errors.length) { SJ.Utils.alert('Excel 里没有可导入的评分行', 'warning'); return; }
                var recs = recordsMap();
                var upd = plan.filter(function (p) { return recs[p.teacher.id]; }).length;
                if (upd) warnings.push('有 ' + upd + ' 位教师本学期已有评分，确认后按文件内容覆盖');

                SJ.Utils.importConfirm({
                    title: '导入' + opt.title + '评分',
                    summary: '文件共 <b>' + plan.length + '</b> 位教师：新增 <b>' + (plan.length - upd) + '</b>，覆盖 <b>' + upd + '</b>',
                    errors: errors,
                    warnings: warnings,
                    okText: '确定导入',
                    onConfirm: function () {
                        var all = SJ.Dao.list(SJ.KEYS.TEACHER_EVAL_RECORDS) || [];
                        var nt = SJ.Utils.normTerm(term);
                        plan.forEach(function (p) {
                            var hit = null;
                            for (var i = 0; i < all.length; i++) {
                                var rr = all[i];
                                if (rr && rr.teacherId === p.teacher.id && rr.sectionKey === opt.key && SJ.Utils.normTerm(rr.term) === nt) { hit = rr; break; }
                            }
                            if (!hit) {
                                hit = {
                                    id: SJ.Utils.genId('TR'), term: term, roundId: round.id, teacherId: p.teacher.id,
                                    scores: {}, sectionKey: opt.key, evaluator: (SJ.Auth.currentUser() || {}).username || '',
                                    week: 0, remark: ''
                                };
                                all.push(hit);
                            }
                            // 只覆盖文件里出现的维度，其余维度保留
                            Object.keys(p.scores).forEach(function (k) { hit.scores[k] = p.scores[k]; });
                            if (p.remark) hit.remark = p.remark;
                            hit.roundId = round.id;
                            hit.updatedAt = new Date().toISOString();
                        });
                        SJ.Dao.save(SJ.KEYS.TEACHER_EVAL_RECORDS, all);
                        render();
                        return { message: '已导入 ' + plan.length + ' 位教师的' + opt.title + '评分（新增 ' + (plan.length - upd) + '，覆盖 ' + upd + '）。' };
                    }
                });
            };
            reader.readAsArrayBuffer(file);
            this.value = '';
        });

        render();
        window.__sjReboot = function () { render(); };
    }

    SJ.TeacherEvalPage = { mount: mount };
})(window);
