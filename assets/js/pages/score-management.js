/**
 * ===================================================================
 * score-management.js  成绩管理
 * ===================================================================
 * 数据：sj_scores
 *   一条记录 = 一个学生 + 一门学科 + 一次考试 + 一个学期
 *   { id, term, studentId, subject(学科名), score, examName, examType, examDate }
 * 录入：按「考试 + 班级 + 学科」出名单，整班填写后一次保存（已有分数自动覆盖）
 * 导入：Excel（学籍号/姓名/班级/学科/成绩/考试/考试日期），先预览再写入
 * ===================================================================
 */
SJ.onReady(function () {
    if (!SJ.Auth.guard()) return;
    var $content = Layout.render('score', { title: '成绩管理', breadcrumb: '系统首页 / 教务处 / 成绩管理' });
    // 与主系统 score-management 一致：内容区整页不滚，只有表格卡片内部滚动 + 表头吸顶
    $content.addClass('is-fill');
    var esc = SJ.Utils.escape;
    var term = SJ.Utils.getCurrentTerm();

    var state = { exam: '', gradeId: '', classId: '', subject: '', kw: '', page: 1, size: 100 };
    var entry = { exam: '', classId: '', subject: '', date: '' };
    var editingId = '';

    // ========== 基础数据 ==========
    var grades = SJ.Dao.listByTerm(SJ.KEYS.GRADES, term) || [];
    var classes = SJ.Dao.listByTerm(SJ.KEYS.CLASSES, term) || [];
    var students = SJ.Dao.listByTerm(SJ.KEYS.STUDENTS, term) || [];
    var subjects = (SJ.Dao.list(SJ.KEYS.SUBJECTS) || []).filter(function (s) {
        return s.enabled !== false && !s.noExam;
    });
    var examTypes = (SJ.Dao.list(SJ.KEYS.EXAM_TYPES) || []).filter(function (e) { return e.enabled !== false; });

    var gradeMap = {}, classMap = {}, stuMap = {};
    grades.forEach(function (g) { gradeMap[g.id] = g.name || ''; });
    classes.forEach(function (c) { classMap[c.id] = c; });
    students.forEach(function (s) { stuMap[s.id] = s; });

    // 班级显示：班级名常已含年级（如「七年级1班」），避免再拼一次变成「七年级七年级1班」
    function joinGradeClass(gradeName, className) {
        var g = String(gradeName || ''), c = String(className || '');
        if (!g) return c;
        if (!c) return g;
        return c.indexOf(g) === 0 ? c : g + c;
    }
    function classNameOf(s) {
        var c = s && classMap[s.classId];
        if (c) return joinGradeClass(gradeMap[c.gradeId] || '', c.name || '');
        return s && joinGradeClass(s.gradeName || '', s.className || '') || '—';
    }
    function scoresOfTerm() {
        var nt = SJ.Utils.normTerm(term);
        return (SJ.Dao.list(SJ.KEYS.SCORES) || []).filter(function (r) {
            return r && SJ.Utils.normTerm(r.term) === nt;
        });
    }
    function examNames() {
        var names = [];
        examTypes.forEach(function (e) { if (e.name && names.indexOf(e.name) < 0) names.push(e.name); });
        scoresOfTerm().forEach(function (r) {
            if (r.examName && names.indexOf(r.examName) < 0) names.push(r.examName);
        });
        return names;
    }
    function subjName(r) {
        // 记录里存的是学科名；老数据可能只有 subjectId
        if (r.subject) return r.subject;
        var s = (SJ.Dao.list(SJ.KEYS.SUBJECTS) || []).filter(function (x) { return x.id === r.subjectId; })[0];
        return s ? s.name : '—';
    }
    function fullScoreOf(name) {
        var s = subjects.filter(function (x) { return x.name === name; })[0];
        return s && Number(s.fullScore) ? Number(s.fullScore) : 100;
    }
    function levelOf(score, full) {
        var p = full ? (Number(score) / full) * 100 : Number(score);
        if (p >= 90) return { text: '优秀', cls: 'sc-lv-high' };
        if (p >= 75) return { text: '良好', cls: 'sc-lv-mid' };
        if (p >= 60) return { text: '及格', cls: 'sc-lv-pass' };
        return { text: '不及格', cls: 'sc-lv-low' };
    }

    // ========== 页面骨架 ==========
    $content.html(
        '<div class="panel is-fill">' +
          '<div class="panel-toolbar">' +
            '<div class="search-box">' +
              '<select class="form-select form-select-sm" id="sc-exam" style="width:auto;min-width:130px;"></select>' +
              '<select class="form-select form-select-sm" id="sc-grade" style="width:auto;min-width:100px;"></select>' +
              '<select class="form-select form-select-sm" id="sc-class" style="width:auto;min-width:110px;"></select>' +
              '<select class="form-select form-select-sm" id="sc-subject" style="width:auto;min-width:100px;"></select>' +
              '<input type="text" class="form-control form-control-sm" id="sc-search" placeholder="🔍 学籍号 / 姓名" style="width:160px;">' +
            '</div>' +
            '<div class="btn-group-action">' +
              '<button class="btn btn-sm btn-outline-secondary" id="sc-template"><i class="bi bi-file-earmark-arrow-down"></i><span>下载模板</span></button>' +
              '<button class="btn btn-sm btn-outline-primary" id="sc-import"><i class="bi bi-upload"></i><span>导入Excel</span></button>' +
              '<button class="btn btn-sm btn-outline-primary" id="sc-export"><i class="bi bi-file-earmark-spreadsheet"></i><span>导出Excel</span></button>' +
              '<button class="btn btn-sm btn-primary" id="sc-add"><i class="bi bi-pencil-square"></i><span>录入成绩</span></button>' +
              '<div class="ds-more">' +
                '<button type="button" class="btn btn-sm btn-outline-secondary ds-more-btn" aria-haspopup="true" aria-expanded="false"><i class="bi bi-three-dots"></i><span>更多</span></button>' +
                '<div class="ds-menu">' +
                  '<div class="ds-menu-label">危险操作</div>' +
                  '<button type="button" class="ds-menu-item is-danger" id="sc-clear-term"><i class="bi bi-trash3"></i><span>清除本学期成绩</span></button>' +
                '</div>' +
              '</div>' +
            '</div>' +
          '</div>' +
          '<div class="tb-statline" id="sc-stats" style="padding:2px 4px 8px;flex-shrink:0;"></div>' +
          '<div class="table-card">' +
            '<table class="data-table table-sm mb-0 sc-table">' +
              '<thead><tr>' +
                '<th style="width:56px;">序号</th>' +
                '<th style="width:120px;">学籍号</th>' +
                '<th>姓名</th>' +
                '<th style="width:130px;">班级</th>' +
                '<th style="width:110px;">学科</th>' +
                '<th style="width:80px;">成绩</th>' +
                '<th style="width:80px;">等级</th>' +
                '<th style="width:140px;">考试</th>' +
                '<th style="width:110px;">考试日期</th>' +
                '<th style="width:140px;">操作</th>' +
              '</tr></thead>' +
              '<tbody id="sc-tbody"></tbody>' +
            '</table>' +
            '<div class="d-flex justify-content-between align-items-center" style="padding:8px 4px;" id="sc-pager"></div>' +
          '</div>' +
        '</div>'
    );

    // ========== 筛选下拉 ==========
    function fillFilters() {
        var exams = examNames();
        $('#sc-exam').html('<option value="">全部考试</option>' + exams.map(function (n) {
            return '<option value="' + esc(n) + '"' + (state.exam === n ? ' selected' : '') + '>' + esc(n) + '</option>';
        }).join(''));
        $('#sc-grade').html('<option value="">全部年级</option>' + grades.map(function (g) {
            return '<option value="' + esc(g.id) + '"' + (state.gradeId === g.id ? ' selected' : '') + '>' + esc(g.name || '') + '</option>';
        }).join(''));
        var clsOpts = classes.filter(function (c) { return !state.gradeId || c.gradeId === state.gradeId; });
        $('#sc-class').html('<option value="">全部班级</option>' + clsOpts.map(function (c) {
            return '<option value="' + esc(c.id) + '"' + (state.classId === c.id ? ' selected' : '') + '>' +
                esc((gradeMap[c.gradeId] || '') + (c.name || '')) + '</option>';
        }).join(''));
        $('#sc-subject').html('<option value="">全部学科</option>' + subjects.map(function (s) {
            return '<option value="' + esc(s.name) + '"' + (state.subject === s.name ? ' selected' : '') + '>' + esc(s.name) + '</option>';
        }).join(''));
        $('#sc-search').val(state.kw);
    }

    function filtered() {
        var kw = state.kw.replace(/\s/g, '');
        return scoresOfTerm().filter(function (r) {
            if (state.exam && r.examName !== state.exam) return false;
            if (state.subject && subjName(r) !== state.subject) return false;
            var stu = stuMap[r.studentId];
            if (state.classId && (!stu || stu.classId !== state.classId)) return false;
            if (state.gradeId) {
                var c = stu && classMap[stu.classId];
                if (!c || c.gradeId !== state.gradeId) return false;
            }
            if (kw) {
                var text = [stu && stu.studentNo, stu && stu.name, subjName(r), r.examName].join('|');
                if (text.indexOf(kw) < 0) return false;
            }
            return true;
        }).sort(function (a, b) {
            var sa = stuMap[a.studentId], sb = stuMap[b.studentId];
            var ca = sa ? classNameOf(sa) : '', cb = sb ? classNameOf(sb) : '';
            if (ca !== cb) return ca.localeCompare(cb, 'zh-CN');
            var na = sa ? (sa.studentNo || '') : '', nb = sb ? (sb.studentNo || '') : '';
            if (na !== nb) return na.localeCompare(nb, 'zh-CN');
            return subjName(a).localeCompare(subjName(b), 'zh-CN');
        });
    }

    // ========== 渲染 ==========
    function render() {
        var list = filtered();
        var total = list.length;
        var sum = 0, pass = 0, excellent = 0;
        list.forEach(function (r) {
            var full = fullScoreOf(subjName(r));
            var v = Number(r.score);
            if (!isNaN(v)) {
                sum += v;
                if (v / (full || 100) * 100 >= 60) pass++;
                if (v / (full || 100) * 100 >= 90) excellent++;
            }
        });
        var avg = total ? Math.round(sum / total * 100) / 100 : 0;
        $('#sc-stats').html('<div class="sc-stat-row">' +
            '<span>记录 <b>' + total + '</b> 条</span>' +
            '<span>平均分 <b>' + (total ? avg : '—') + '</b></span>' +
            '<span>及格率 <b>' + (total ? Math.round(pass / total * 1000) / 10 + '%' : '—') + '</b></span>' +
            '<span>优秀率 <b>' + (total ? Math.round(excellent / total * 1000) / 10 + '%' : '—') + '</b></span>' +
            '<span>考试 <b>' + (state.exam || '全部') + '</b></span>' +
            '<span>学期 <b>' + esc(term) + '</b></span>' +
            '</div>');
        SJ.Utils.emptyActionGuard(total === 0, ['#sc-export'], ['#sc-clear-term']);

        var pg = SJ.Utils.paginate(list, state.page, state.size);
        state.page = pg.page;

        if (!pg.total) {
            $('#sc-tbody').html('<tr><td colspan="10" class="empty-tip">' +
                (scoresOfTerm().length ? '当前筛选条件下没有成绩记录' : '本学期还没有成绩，点「录入成绩」或「导入Excel」开始') + '</td></tr>');
            $('#sc-pager').html('');
            return;
        }

        var html = '';
        pg.list.forEach(function (r, i) {
            var stu = stuMap[r.studentId];
            var subj = subjName(r);
            var full = fullScoreOf(subj);
            var lv = levelOf(r.score, full);
            html += '<tr data-id="' + esc(r.id) + '">' +
                '<td>' + ((pg.page - 1) * pg.size + i + 1) + '</td>' +
                '<td class="sc-mono">' + esc(stu ? (stu.studentNo || '') : '（学生已删除）') + '</td>' +
                '<td>' + esc(stu ? (stu.name || '') : '—') + '</td>' +
                '<td>' + esc(stu ? classNameOf(stu) : '—') + '</td>' +
                '<td>' + esc(subj) + '</td>' +
                '<td class="sc-mono"><b>' + esc(r.score) + '</b><span class="text-muted" style="font-size:11px;">/' + full + '</span></td>' +
                '<td class="' + lv.cls + '">' + lv.text + '</td>' +
                '<td>' + esc(r.examName || '') + '</td>' +
                '<td>' + esc(r.examDate || '') + '</td>' +
                '<td>' +
                    '<button class="btn btn-outline-primary btn-sm me-1 sc-edit" data-id="' + esc(r.id) + '">修改</button>' +
                    '<button class="btn btn-outline-danger btn-sm sc-del" data-id="' + esc(r.id) + '">删除</button>' +
                '</td>' +
            '</tr>';
        });
        $('#sc-tbody').html(html);

        $('#sc-pager').html('<span class="text-muted" style="font-size:13px;">共 ' + pg.total + ' 条 · 第 ' + pg.page + '/' + pg.pages + ' 页</span>' +
            '<span class="sc-btn-gap">' +
              '<button class="btn btn-sm btn-outline-secondary" id="sc-prev"' + (pg.page <= 1 ? ' disabled' : '') + '>上一页</button>' +
              '<button class="btn btn-sm btn-outline-secondary" id="sc-next"' + (pg.page >= pg.pages ? ' disabled' : '') + '>下一页</button>' +
            '</span>');
    }

    // ========== 筛选事件 ==========
    $(document).on('change', '#sc-exam', function () { state.exam = $(this).val() || ''; state.page = 1; render(); });
    $(document).on('change', '#sc-grade', function () {
        state.gradeId = $(this).val() || '';
        state.classId = '';
        state.page = 1;
        fillFilters();
        render();
    });
    $(document).on('change', '#sc-class', function () { state.classId = $(this).val() || ''; state.page = 1; render(); });
    $(document).on('change', '#sc-subject', function () { state.subject = $(this).val() || ''; state.page = 1; render(); });
    $(document).on('input', '#sc-search', function () { state.kw = String($(this).val() || ''); state.page = 1; render(); });
    $(document).on('click', '#sc-prev', function () { state.page--; render(); });
    $(document).on('click', '#sc-next', function () { state.page++; render(); });

    // ========== 录入（整班） ==========
    function fillEntrySelects() {
        var exams = examNames();
        $('#sc-en-exam').html(exams.map(function (n) {
            return '<option value="' + esc(n) + '">' + esc(n) + '</option>';
        }).join(''));
        var clsOpts = classes.slice().sort(function (a, b) {
            return classNameOf({ classId: a.id }).localeCompare(classNameOf({ classId: b.id }), 'zh-CN');
        });
        $('#sc-en-class').html('<option value="">请选择班级</option>' + clsOpts.map(function (c) {
            return '<option value="' + esc(c.id) + '">' + esc((gradeMap[c.gradeId] || '') + (c.name || '')) + '</option>';
        }).join(''));
        $('#sc-en-subject').html('<option value="">请选择学科</option>' + subjects.map(function (s) {
            return '<option value="' + esc(s.name) + '">' + esc(s.name) + '</option>';
        }).join(''));
        if (state.exam) $('#sc-en-exam').val(state.exam);
        if (state.classId) $('#sc-en-class').val(state.classId);
        if (state.subject) $('#sc-en-subject').val(state.subject);
        $('#sc-en-date').val(new Date().toISOString().slice(0, 10));
    }

    function renderEntryRows() {
        entry.exam = $('#sc-en-exam').val() || '';
        entry.classId = $('#sc-en-class').val() || '';
        entry.subject = $('#sc-en-subject').val() || '';
        entry.date = $('#sc-en-date').val() || '';

        if (!entry.classId || !entry.subject || !entry.exam) {
            $('#sc-en-tbody').html('<tr><td colspan="5" class="empty-tip">请先选择考试、班级、学科</td></tr>');
            $('#sc-en-tip').text('选择考试、班级、学科后，下方显示该班学生名单');
            $('#sc-en-count').text('');
            return;
        }
        var list = students.filter(function (s) { return s.classId === entry.classId; })
            .slice().sort(function (a, b) {
                var na = a.studentNo || '', nb = b.studentNo || '';
                if (na !== nb) return na.localeCompare(nb, 'zh-CN');
                return String(a.name || '').localeCompare(String(b.name || ''), 'zh-CN');
            });
        if (!list.length) {
            $('#sc-en-tbody').html('<tr><td colspan="5" class="empty-tip">该班级在本学期没有学生，请先在【学生名册】导入</td></tr>');
            $('#sc-en-count').text('');
            return;
        }
        var existing = {};
        scoresOfTerm().forEach(function (r) {
            if (r.examName === entry.exam && subjName(r) === entry.subject) existing[r.studentId] = r;
        });
        var full = fullScoreOf(entry.subject);
        var html = '', filled = 0;
        list.forEach(function (s, i) {
            var cur = existing[s.id];
            var val = cur ? cur.score : '';
            if (val !== '' && val !== null && val !== undefined) filled++;
            html += '<tr data-sid="' + esc(s.id) + '">' +
                '<td>' + (i + 1) + '</td>' +
                '<td class="sc-mono">' + esc(s.studentNo || '') + '</td>' +
                '<td>' + esc(s.name || '') + '</td>' +
                '<td><input type="number" class="form-control form-control-sm sc-input" min="0" max="' + full + '" step="0.5" value="' + (val === '' ? '' : esc(val)) + '" placeholder="0-' + full + '"></td>' +
                '<td class="sc-lv">' + (val === '' ? '—' : levelOf(val, full).text) + '</td>' +
            '</tr>';
        });
        $('#sc-en-tbody').html(html);
        $('#sc-en-tip').text('考试：' + entry.exam + ' · 学科：' + entry.subject + '（满分 ' + full + '）· 已有分数已带入，留空表示不录入');
        $('#sc-en-count').text('已填 ' + filled + ' / ' + list.length + ' 人');
    }

    $(document).on('click', '#sc-add', function () {
        if (!students.length) { SJ.Utils.alert('本学期还没有学生，请先在【学生名册】导入学生数据', 'warning'); return; }
        fillEntrySelects();
        renderEntryRows();
        bootstrap.Modal.getOrCreateInstance(document.getElementById('scEntryModal')).show();
    });
    $(document).on('change', '#sc-en-exam, #sc-en-class, #sc-en-subject, #sc-en-date', renderEntryRows);
    $(document).on('input', '.sc-entry-table input.sc-input', function () {
        var full = fullScoreOf(entry.subject);
        var v = $(this).val();
        var $lv = $(this).closest('tr').find('.sc-lv');
        if (v === '') { $lv.text('—'); $(this).closest('tr').removeClass('sc-fail'); }
        else {
            var lv = levelOf(v, full);
            $lv.text(lv.text);
            $(this).closest('tr').toggleClass('sc-fail', lv.text === '不及格');
        }
        var filled = 0;
        $('#sc-en-tbody input.sc-input').each(function () { if ($(this).val() !== '') filled++; });
        $('#sc-en-count').text('已填 ' + filled + ' / ' + $('#sc-en-tbody tr').length + ' 人');
    });
    $(document).on('click', '#sc-en-clear', function () {
        $('#sc-en-tbody input.sc-input').val('').trigger('input');
    });

    $(document).on('click', '#sc-en-save', function () {
        if (!entry.exam || !entry.classId || !entry.subject) {
            SJ.Utils.alert('请先选择考试、班级、学科', 'warning'); return;
        }
        var full = fullScoreOf(entry.subject);
        var bad = [];
        $('#sc-en-tbody tr[data-sid]').each(function () {
            var v = $(this).find('input.sc-input').val();
            if (v === '') return;
            var n = Number(v);
            if (isNaN(n) || n < 0 || n > full) bad.push($(this).find('td').eq(2).text() + '：' + v);
        });
        if (bad.length) {
            SJ.Utils.alert('以下分数超出 0-' + full + ' 范围，请修正后再保存：\n' + bad.slice(0, 10).join('\n'), 'warning');
            return;
        }
        var all = SJ.Dao.list(SJ.KEYS.SCORES) || [];
        var nt = SJ.Utils.normTerm(term);
        var written = 0;
        $('#sc-en-tbody tr[data-sid]').each(function () {
            var sid = String($(this).data('sid'));
            var v = $(this).find('input.sc-input').val();
            if (v === '') return;
            var score = Math.round(Number(v) * 100) / 100;
            var hit = null;
            for (var i = 0; i < all.length; i++) {
                var r = all[i];
                if (r && r.studentId === sid && SJ.Utils.normTerm(r.term) === nt &&
                    subjName(r) === entry.subject && r.examName === entry.exam) { hit = r; break; }
            }
            if (hit) {
                hit.score = score;
                if (entry.date) hit.examDate = entry.date;
            } else {
                all.push({
                    id: SJ.Utils.genId('SC'), term: term, studentId: sid,
                    subject: entry.subject, score: score,
                    examName: entry.exam, examType: entry.exam, examDate: entry.date || ''
                });
            }
            written++;
        });
        if (!written) { SJ.Utils.alert('没有填写任何分数', 'info'); return; }
        SJ.Dao.save(SJ.KEYS.SCORES, all);
        bootstrap.Modal.getInstance(document.getElementById('scEntryModal')).hide();
        fillFilters();
        render();
        SJ.Utils.alert('已保存 ' + written + ' 条成绩', 'success');
    });

    // ========== 单条修改 / 删除 ==========
    $(document).on('click', '.sc-edit', function () {
        var id = String($(this).data('id'));
        var r = (SJ.Dao.list(SJ.KEYS.SCORES) || []).filter(function (x) { return x.id === id; })[0];
        if (!r) return;
        editingId = id;
        var stu = stuMap[r.studentId];
        $('#sc-ed-who').html('<b>' + esc(stu ? stu.name : '—') + '</b> · ' + esc(classNameOf(stu || {})) +
            ' · ' + esc(subjName(r)) + ' · ' + esc(r.examName || '') + '（满分 ' + fullScoreOf(subjName(r)) + '）');
        $('#sc-ed-score').val(r.score);
        $('#sc-ed-date').val(r.examDate || '');
        bootstrap.Modal.getOrCreateInstance(document.getElementById('scEditModal')).show();
    });

    $(document).on('click', '#sc-ed-save', function () {
        var all = SJ.Dao.list(SJ.KEYS.SCORES) || [];
        var r = all.filter(function (x) { return x.id === editingId; })[0];
        if (!r) return;
        var full = fullScoreOf(subjName(r));
        var v = Number($('#sc-ed-score').val());
        if (isNaN(v) || v < 0 || v > full) { SJ.Utils.alert('分数需在 0-' + full + ' 之间', 'warning'); return; }
        r.score = Math.round(v * 100) / 100;
        r.examDate = $('#sc-ed-date').val() || r.examDate || '';
        SJ.Dao.save(SJ.KEYS.SCORES, all);
        bootstrap.Modal.getInstance(document.getElementById('scEditModal')).hide();
        render();
        SJ.Utils.alert('已保存', 'success');
    });

    $(document).on('click', '.sc-del', function () {
        var id = String($(this).data('id'));
        var all = SJ.Dao.list(SJ.KEYS.SCORES) || [];
        var r = all.filter(function (x) { return x.id === id; })[0];
        if (!r) return;
        var stu = stuMap[r.studentId];
        SJ.Utils.confirm('确定删除「' + (stu ? stu.name : '') + ' · ' + subjName(r) + ' · ' + (r.examName || '') + '」这条成绩吗？', function () {
            SJ.Dao.save(SJ.KEYS.SCORES, all.filter(function (x) { return x.id !== id; }));
            render();
            SJ.Utils.alert('已删除', 'success');
        });
    });

    $(document).on('click', '#sc-clear-term', function () {
        var list = scoresOfTerm();
        if (!list.length) { SJ.Utils.alert('本学期没有成绩数据', 'info'); return; }
        if (SJ.AdminGuard && typeof SJ.AdminGuard.pass === 'function'
            && !SJ.AdminGuard.pass('清除学期成绩', this, 'click')) return;
        SJ.Utils.confirm('确定清除 ' + term + ' 的 ' + list.length + ' 条成绩记录吗？\n其他学期的成绩不受影响，此操作不可恢复！', function () {
            var nt = SJ.Utils.normTerm(term);
            var keep = (SJ.Dao.list(SJ.KEYS.SCORES) || []).filter(function (r) {
                return SJ.Utils.normTerm(r && r.term) !== nt;
            });
            SJ.Dao.save(SJ.KEYS.SCORES, keep);
            state.page = 1;
            fillFilters();
            render();
            SJ.Utils.alert('已清除 ' + list.length + ' 条成绩', 'success');
        });
    });

    // ========== 导出 / 模板 ==========
    var HEADERS = ['序号', '学籍号', '姓名', '班级', '学科', '成绩', '等级', '考试', '考试日期'];
    var COLS = HEADERS.length;

    function buildRows(list) {
        return list.map(function (r, i) {
            var stu = stuMap[r.studentId];
            var subj = subjName(r);
            return [i + 1, stu ? (stu.studentNo || '') : '', stu ? (stu.name || '') : '',
                stu ? classNameOf(stu) : '', subj, Number(r.score) || 0,
                levelOf(r.score, fullScoreOf(subj)).text, r.examName || '', r.examDate || ''];
        });
    }

    $(document).on('click', '#sc-export', function () {
        if (!window.XLSX || !window.ExcelExport) { SJ.Utils.alert('导出组件未加载，请刷新页面后重试', 'warning'); return; }
        var list = filtered();
        if (!list.length) { SJ.Utils.alert('当前没有可导出的成绩', 'warning'); return; }
        var aoa = [[ExcelExport.buildExportTitle(term, '成绩表' + (state.exam ? '（' + state.exam + '）' : ''))], HEADERS.slice()].concat(buildRows(list));
        var ws = XLSX.utils.aoa_to_sheet(aoa);
        var foot = ExcelExport.appendFooterRows(aoa, COLS, (SJ.SCHOOL && SJ.SCHOOL.nameCN) || '');
        ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: COLS - 1 } }].concat(foot.merges);
        ws['!cols'] = ExcelExport.autoColWidths(aoa, 1, aoa.length);
        ExcelExport.applyStandardSheetStyle(ws, COLS, aoa.length, { leftAlignCols: [2, 3, 4] });
        var wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '成绩表');
        ExcelExport.saveWorkbook(wb, ExcelExport.makeFileName(term, '成绩表' + (state.exam ? '（' + state.exam + '）' : ''), '导出'));
        SJ.Utils.alert('导出成功', 'success');
    });

    $(document).on('click', '#sc-template', function () {
        if (!window.XLSX || !window.ExcelExport) { SJ.Utils.alert('导出组件未加载，请刷新页面后重试', 'warning'); return; }
        var aoa = [[ExcelExport.buildExportTitle(term, '成绩导入模板')], HEADERS.slice()];
        for (var i = 0; i < 20; i++) aoa.push([i + 1, '', '', '', '', '', '', '', '']);
        var ws = XLSX.utils.aoa_to_sheet(aoa);
        ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: COLS - 1 } }];
        ws['!cols'] = ExcelExport.autoColWidths(aoa, 1, aoa.length);
        ExcelExport.applyStandardSheetStyle(ws, COLS, aoa.length, { hasFooter: false, leftAlignCols: [2, 3, 4] });
        var wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '成绩导入');
        ExcelExport.saveWorkbook(wb, ExcelExport.makeFileName(term, '成绩导入模板', '模板'));
    });

    // ========== 导入 ==========
    var $file = $('<input type="file" id="sc-import-file" accept=".xlsx,.xls" style="display:none;">');
    $('body').append($file);
    $(document).on('click', '#sc-import', function () { $('#sc-import-file').click(); });

    $(document).on('change', '#sc-import-file', function () {
        var file = this.files && this.files[0];
        if (!file) return;
        var reader = new FileReader();
        reader.onload = function (e) {
            var wb;
            try { wb = XLSX.read(e.target.result, { type: 'array' }); }
            catch (err) { SJ.Utils.alert('Excel 读取失败：' + (err && err.message ? err.message : err), 'error'); return; }

            // 学生索引：学籍号优先，姓名重复时用班级消歧
            var byNo = {}, byName = {};
            students.forEach(function (s) {
                if (s.studentNo) byNo[String(s.studentNo).trim().toUpperCase()] = s;
                var k = String(s.name || '').replace(/\s/g, '');
                (byName[k] = byName[k] || []).push(s);
            });

            var subjectNames = subjects.map(function (s) { return String(s.name || '').replace(/\s/g, ''); });
            function normHead(h) {
                return String(h == null ? '' : h).replace(/[（(].*?[)）]/g, '').replace(/\s/g, '');
            }
            function guessExam(text) {
                var s = String(text || '');
                var t = (examTypes || []).filter(function (x) { return x && x.name && s.indexOf(x.name) >= 0; })[0];
                if (t) return t.name;
                var m = /(期中|期末|月考|模拟|单元|阶段|联考|统考)[^\s，。；、]{0,8}/.exec(s);
                return m ? m[0] : '';
            }
            var fallbackExam = state.exam || guessExam(file.name) || ((examTypes[0] && examTypes[0].name) || '期中考试');

            var errors = [], warnings = [], plan = [], seen = {}, missExam = 0, emptySheets = 0, wideUsed = 0, unknownSeen = {};
            var multi = wb.SheetNames.length > 1;

            function findStudent(rawNo, rawName, clsText) {
                var stu = null;
                if (rawNo) stu = byNo[String(rawNo).toUpperCase()] || null;
                if (!stu && rawName) {
                    var cand = byName[String(rawName).replace(/\s/g, '')] || [];
                    if (cand.length === 1) stu = cand[0];
                    else if (cand.length > 1 && clsText) {
                        var hit = cand.filter(function (s) { return classNameOf(s).replace(/\s/g, '') === clsText; });
                        if (hit.length === 1) stu = hit[0];
                    }
                }
                return stu;
            }

            function addScore(stu, subject, score, exam, date, where, rawScore) {
                var full = fullScoreOf(subject);
                if (isNaN(score) || score < 0 || score > full) {
                    errors.push(where + '：' + (stu.name || '') + ' 的「' + subject + '」成绩「' + rawScore + '」超出 0-' + full + ' 范围');
                    return;
                }
                var key = stu.id + '|' + subject + '|' + exam;
                if (seen[key]) { errors.push(where + '：' + (stu.name || '') + ' 的「' + subject + ' · ' + exam + '」在文件中重复'); return; }
                seen[key] = 1;
                plan.push({ student: stu, subject: subject, score: Math.round(score * 100) / 100, exam: exam, date: date });
            }

            // 一个工作簿可能按班分多个表；两种版式都认：
            //   长表「学籍号 / 姓名 / 学科 / 成绩（/ 考试 / 日期）」——本系统模板
            //   宽表「学籍号 / 姓名 / 年级班级 / 语文 / 数学 …」——主系统导出的成绩单与模板
            wb.SheetNames.forEach(function (sn) {
                var data = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '' });
                if (!data || data.length < 2) { emptySheets++; return; }

                var headerIdx = 0, found = false;
                for (var hi = 0; hi < Math.min(8, data.length); hi++) {
                    if ((data[hi] || []).some(function (c) { return /学籍号|学号|姓名/.test(String(c || '')); })) { headerIdx = hi; found = true; break; }
                }
                if (!found) { emptySheets++; return; }

                var header = data[headerIdx] || [];
                var idx = { no: -1, name: -1, cls: -1, subject: -1, score: -1, exam: -1, date: -1 };
                var subjCols = [], unknownCols = [];
                header.forEach(function (h, i) {
                    var s = normHead(h);
                    if (/^(学籍号|学号)$/.test(s)) idx.no = i;
                    else if (/^(姓名|学生姓名)$/.test(s)) idx.name = i;
                    else if (/^(班级|所在班级|年级班级|班别)$/.test(s)) idx.cls = i;
                    else if (/^(学科|科目)$/.test(s)) idx.subject = i;
                    else if (/^(成绩|分数|得分)$/.test(s)) idx.score = i;
                    else if (/^(考试|考试名称|考试类型|考试名称类型)$/.test(s)) idx.exam = i;
                    else if (/^(考试日期|日期)$/.test(s)) idx.date = i;
                    else if (s) {
                        // 学科列可能是「语文」「语文成绩」「语文(100)」三种写法
                        var base = s.replace(/(成绩|分数|得分)$/, '');
                        if (subjectNames.indexOf(s) >= 0) subjCols.push({ col: i, name: s });
                        else if (subjectNames.indexOf(base) >= 0) subjCols.push({ col: i, name: base });
                        else if (!/序号|考号|性别|学期|年级|总分|平均|名次|排名|等级|备注|分数段|率$/.test(s)) unknownCols.push({ col: i, name: s });
                    }
                });

                var isLong = idx.subject >= 0 && idx.score >= 0;
                var isWide = !isLong && subjCols.length > 0;
                if (idx.no < 0 && idx.name < 0) { emptySheets++; return; }
                if (!isLong && !isWide) { emptySheets++; return; }
                if (isWide) wideUsed++;

                // 表格标题行 / 文件名里的考试名（如「期中考试成绩单」）
                var hint = '';
                for (var t = 0; t < headerIdx; t++) hint += ' ' + (data[t] || []).join(' ');
                var defaultExam = guessExam(hint) || fallbackExam;

                for (var r = headerIdx + 1; r < data.length; r++) {
                    var row = data[r] || [];
                    var rawNo = idx.no >= 0 ? String(row[idx.no] == null ? '' : row[idx.no]).trim() : '';
                    var rawName = idx.name >= 0 ? String(row[idx.name] == null ? '' : row[idx.name]).trim() : '';
                    var clsText = idx.cls >= 0 ? String(row[idx.cls] == null ? '' : row[idx.cls]).replace(/\s/g, '') : '';
                    var where = (multi ? '「' + String(sn).slice(0, 12) + '」' : '') + '第' + (r + 1) + '行';

                    if (!rawNo && !rawName) continue;
                    // 导出表底部的统计行
                    if (/^(合计|小计|总计|平均|平均分|班级平均|年级平均|及格率|优秀率|最高分|最低分|最高|最低|名次|统计)/.test(rawName.replace(/\s/g, ''))) continue;

                    var stu = findStudent(rawNo, rawName, clsText);
                    if (!stu) { errors.push(where + '：找不到学生「' + (rawNo || rawName) + '」'); continue; }

                    var examRow = idx.exam >= 0 ? String(row[idx.exam] == null ? '' : row[idx.exam]).trim() : '';
                    var exam = examRow || defaultExam;
                    if (!examRow) missExam++;
                    var date = idx.date >= 0 ? normDate(String(row[idx.date] == null ? '' : row[idx.date]).trim()) : '';

                    if (isLong) {
                        var subject = normHead(row[idx.subject]);
                        var scoreRaw = String(row[idx.score] == null ? '' : row[idx.score]).replace(/[^\d.\-]/g, '');
                        if (!subject) { errors.push(where + '：缺少学科'); continue; }
                        if (subjectNames.indexOf(subject) < 0) {
                            errors.push(where + '：学科「' + subject + '」不在学科设置中（或已停用/不计考试）');
                            continue;
                        }
                        if (scoreRaw === '') { errors.push(where + '：缺少成绩'); continue; }
                        addScore(stu, subject, Number(scoreRaw), exam, date, where, row[idx.score]);
                    } else {
                        for (var c = 0; c < subjCols.length; c++) {
                            var cell = row[subjCols[c].col];
                            var txt = String(cell == null ? '' : cell).replace(/[^\d.\-]/g, '');
                            if (txt === '') continue;   // 缺考/未录入留空
                            addScore(stu, subjCols[c].name, Number(txt), exam, date, where, cell);
                        }
                        for (var u = 0; u < unknownCols.length; u++) {
                            if (String(row[unknownCols[u].col] == null ? '' : row[unknownCols[u].col]).replace(/[^\d.\-]/g, '') !== '') unknownSeen[unknownCols[u].name] = 1;
                        }
                    }
                }
            });

            if (!plan.length && !errors.length) {
                SJ.Utils.alert(emptySheets
                    ? 'Excel 里没有识别到成绩列：需要「学籍号（或姓名）+ 学科 + 成绩」三列，或「学籍号/姓名/年级班级 + 各学科」的宽表；学科列名要与「学科管理」里的名称一致'
                    : 'Excel 里没有可导入的成绩行', 'warning');
                return;
            }
            if (missExam) warnings.push('有 ' + missExam + ' 行没填「考试」，已按表格标题/文件名里的考试名（无则用当前筛选的「' + fallbackExam + '」）归档');
            if (wideUsed) warnings.push('按主系统「一列一学科」的成绩单版式解析，共 ' + wideUsed + ' 个工作表');
            var unknownNames = Object.keys(unknownSeen);
            if (unknownNames.length) warnings.push('以下列在「学科管理」里没有对应学科，已跳过：' + unknownNames.join('、'));
            var existing = scoresOfTerm();
            var upd = plan.filter(function (p) {
                return existing.some(function (r) { return r.studentId === p.student.id && subjName(r) === p.subject && r.examName === p.exam; });
            }).length;

            SJ.Utils.importConfirm({
                title: '导入成绩',
                summary: '文件共 <b>' + plan.length + '</b> 条有效成绩：新增 <b>' + (plan.length - upd) + '</b> 条，覆盖已有 <b>' + upd + '</b> 条',
                errors: errors,
                warnings: warnings,
                okText: '确定导入',
                onConfirm: function () {
                    var all = SJ.Dao.list(SJ.KEYS.SCORES) || [];
                    var nt = SJ.Utils.normTerm(term);
                    plan.forEach(function (p) {
                        var hit = null;
                        for (var i = 0; i < all.length; i++) {
                            var r = all[i];
                            if (r && r.studentId === p.student.id && SJ.Utils.normTerm(r.term) === nt &&
                                subjName(r) === p.subject && r.examName === p.exam) { hit = r; break; }
                        }
                        if (hit) {
                            hit.score = p.score;
                            if (p.date) hit.examDate = p.date;
                        } else {
                            all.push({
                                id: SJ.Utils.genId('SC'), term: term, studentId: p.student.id,
                                subject: p.subject, score: p.score, examName: p.exam, examType: p.exam, examDate: p.date || ''
                            });
                        }
                    });
                    SJ.Dao.save(SJ.KEYS.SCORES, all);
                    // 导入后把筛选切到这一次导入的考试：否则默认筛选停在旧考试，看起来像「导入没生效」
                    var inPlan = {};
                    plan.forEach(function (p) { if (p.exam) inPlan[p.exam] = 1; });
                    var planExams = Object.keys(inPlan);
                    if (planExams.length === 1 && state.exam !== planExams[0]) { state.exam = planExams[0]; state.page = 1; }
                    fillFilters();
                    render();
                    return { message: '已导入 ' + plan.length + ' 条成绩（新增 ' + (plan.length - upd) + '，覆盖 ' + upd + '）。' };
                }
            });
        };
        reader.readAsArrayBuffer(file);
        this.value = '';
    });

    function normDate(v) {
        if (!v) return '';
        var s = String(v).trim();
        if (/^\d{5}$/.test(s)) {   // Excel 序列号
            var d0 = new Date(Date.UTC(1899, 11, 30) + Number(s) * 86400000);
            if (!isNaN(d0.getTime())) return d0.toISOString().slice(0, 10);
        }
        var m = s.match(/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})/);
        if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
        return s.slice(0, 10);
    }

    // ========== 启动 ==========
    var exams0 = examNames();
    if (!state.exam) {
        // 默认选中最近一次有数据的考试，没有就选第一个考试类型
        var used = {};
        scoresOfTerm().forEach(function (r) { if (r.examName) used[r.examName] = (used[r.examName] || 0) + 1; });
        state.exam = Object.keys(used).sort(function (a, b) { return used[b] - used[a]; })[0] || '';
        void exams0;
    }
    fillFilters();
    render();
    window.__sjReboot = function () { fillFilters(); render(); };
});
