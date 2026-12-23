/**
 * ===================================================================
 * legacy-import.js  实时教学运行 · 顶栏「📥 数据导入」弹窗逻辑
 * ===================================================================
 * 弹窗条目（与旧版实时教学运行一致，按主系统实时教学大屏实际读取的数据集映射）：
 *   ① 教职工名册        → TEACHERS（姓名 / 工号 / 部门 / 职务 / 不带课）→ 任课教师统计、状态卡片墙、一周课时
 *   ② 学生名册 + 班级   → STUDENTS + CLASSES + GRADES（年级 / 班级 / 性别 / 住校情况 / 类型）→ 各年级班级人数统计
 *   ③ 班主任管理        → CLASSES.headTeacher / headTeacherId
 *   ④ 课程表            → SCHEDULE_TIMETABLE（学期 / 班级 / 星期 / 节次 / 学科 / 教师）→ 上课中/空闲/矩阵/各班进度
 *   ⑤ 一键导入全部      → 数据包 .json（sj-dept-package，主系统「系统设置 → 数据导入 → 导出数据包」）
 *                          一次带入课表、作息时间、学科、值周安排、周末留校登记等全部大屏数据
 *   底栏：清除所有数据 / 导出当前数据 / 刷新状态 / 确定
 * Excel 解析与写库复用 quick-import.js（SJ.QuickImport.pick），
 * 数据包导入/导出复用 data-package.js（SJ.DataPackage）与 import-hub.js（SJ.ImportHub）。
 * =================================================================== */
try {
(function () {
    'use strict';
    if (typeof SJ === 'undefined' || typeof SJ.onReady !== 'function') return;

    var LABEL = { teacher: '教职工名册', student: '学生名册与班级', headteacher: '班主任管理', timetable: '课程表' };
    /* 弹窗条目 → QuickImport 模块键（课程表走班级课表网格导入，写 SCHEDULE_TIMETABLE） */
    var KIND = { teacher: 'teacher', student: 'student', headteacher: 'headteacher', timetable: 'course' };

    function sameTerm(v, term) {
        try { return !v || SJ.Utils.sameTerm(v, term); } catch (e) { return !v || v === term; }
    }

    function snapshot() {
        var term = SJ.Utils.getCurrentTerm();
        var teachers = SJ.Dao.listByTerm(SJ.KEYS.TEACHERS, term) || [];
        var students = SJ.Dao.listByTerm(SJ.KEYS.STUDENTS, term) || [];
        var classes = SJ.Dao.listByTerm(SJ.KEYS.CLASSES, term) || [];
        var timetable = (SJ.Dao.listByTerm(SJ.KEYS.SCHEDULE_TIMETABLE, term) || []).filter(function (t) {
            return t && !t.fixedMeeting && !t.fixedLabor;
        });
        return { term: term, teachers: teachers, students: students, classes: classes, timetable: timetable };
    }

    function setRowStatus(key, count, unit) {
        if (key === 'all') {
            var ds = 0;
            try {
                // 只统计真正的业务数据集（内置默认年级、默认学科、默认作息等字典不算「已导入」）
                var BIZ = { CLASSES: 1, STUDENTS: 1, TEACHERS: 1, COURSES: 1, SCHEDULE_HOURS: 1, SCHEDULE_TIMETABLE: 1, WEEK_DUTY_V1: 1, WEEKEND_STAY: 1, DORM_STAY_V1: 1 };
                var col = (SJ.DataPackage && SJ.DataPackage.collect()) || { data: {} };
                Object.keys(col.data || {}).forEach(function (k) { if (BIZ[k]) ds++; });
            } catch (e) { ds = 0; }
            var $a = $('.entry-import-status[data-status="all"]');
            if (!$a.length) return;
            if (ds > 0) $a.addClass('done').text('已导入 ' + ds + ' 类数据');
            else $a.removeClass('done').text('尚未导入（主系统导出的 .json 数据包）');
            return;
        }
        var $s = $('.entry-import-status[data-status="' + key + '"]');
        if (!$s.length) return;
        if (count > 0) $s.addClass('done').text('已导入 ' + count + ' ' + unit);
        else $s.removeClass('done').text('尚未导入');
    }

    function refreshEntryImportStatus() {
        try {
            var s = snapshot();
            setRowStatus('teacher', s.teachers.length, '人');
            setRowStatus('student', s.students.length + s.classes.length, '条');
            setRowStatus('headteacher', s.classes.filter(function (c) { return c && (c.headTeacher || c.headTeacherId); }).length, '个班级');
            setRowStatus('timetable', s.timetable.length, '条');
            setRowStatus('all');
        } catch (e) { }
    }

    function showEntryImportModal() {
        var el = document.getElementById('entryImportModal');
        if (!el || typeof bootstrap === 'undefined' || !bootstrap.Modal) return;
        refreshEntryImportStatus();
        bootstrap.Modal.getOrCreateInstance(el).show();
    }

    /* 写库落盘后：就地重绘大屏（不整页刷新，导入弹窗保持打开）+ 刷新条目计数 */
    function afterDataChanged() {
        refreshEntryImportStatus();
        var run = function () {
            try { if (typeof window.__rtRefresh === 'function') window.__rtRefresh(); } catch (e) { }
            try { refreshEntryImportStatus(); } catch (e2) { }
        };
        try {
            if (SJ.Store && typeof SJ.Store.flush === 'function') SJ.Store.flush().then(run, run);
            else setTimeout(run, 60);
        } catch (e) { setTimeout(run, 60); }
    }

    /* ========== 行内「导入」：Excel 走 QuickImport；一键导入全部打开数据包面板 ========== */
    function onGo() {
        var type = String($(this).data('type') || '');
        if (type === 'all') {
            if (SJ.ImportHub && typeof SJ.ImportHub.openPkgImport === 'function') SJ.ImportHub.openPkgImport();
            return;
        }
        var kind = KIND[type];
        if (!kind) return;
        if (SJ.QuickImport && typeof SJ.QuickImport.pick === 'function') {
            SJ.QuickImport.pick(kind, function () { afterDataChanged(); });
        } else {
            SJ.Utils.alert('导入组件未加载，请重启系统后重试', 'error');
        }
    }

    /* ========== 行内「清除」：按当前学期清除对应数据集（先验证账号，再二次确认） ========== */
    function onClear() {
        if (!SJ.AdminGuard || typeof SJ.AdminGuard.pass !== 'function') return;
        if (!SJ.AdminGuard.pass('清除导入数据', this, 'click')) return;
        var key = String($(this).data('clear') || '');
        var term = SJ.Utils.getCurrentTerm();
        function dropTerm(daoKey) {
            var all = SJ.Dao.list(daoKey) || [];
            var remain = all.filter(function (x) { return !sameTerm(x && x.term, term); });
            var removed = all.length - remain.length;
            if (removed) SJ.Dao.save(daoKey, remain);
            return removed;
        }
        try {
            if (key === 'teacher') {
                var ts = (SJ.Dao.listByTerm(SJ.KEYS.TEACHERS, term) || []);
                if (!ts.length) { SJ.Utils.alert('当前学期暂无教职工名册数据，无需清除', 'info'); return; }
                SJ.Utils.confirm('确定清除当前学期（' + term + '）的 ' + ts.length + ' 名教职工数据吗？清除后不可恢复。', function () {
                    var n = dropTerm(SJ.KEYS.TEACHERS);
                    afterDataChanged();
                    SJ.Utils.alert('已清除本学期 ' + n + ' 名教职工数据', 'success');
                }, null, '清除教职工名册');
            } else if (key === 'student') {
                var stus = SJ.Dao.listByTerm(SJ.KEYS.STUDENTS, term) || [];
                var clss = SJ.Dao.listByTerm(SJ.KEYS.CLASSES, term) || [];
                if (!stus.length && !clss.length) { SJ.Utils.alert('当前学期暂无学生名册数据，无需清除', 'info'); return; }
                SJ.Utils.confirm('确定清除当前学期（' + term + '）的 ' + stus.length + ' 名学生、' + clss.length + ' 个班级（含年级）数据吗？清除后不可恢复。', function () {
                    var n = dropTerm(SJ.KEYS.STUDENTS) + dropTerm(SJ.KEYS.CLASSES) + dropTerm(SJ.KEYS.GRADES);
                    afterDataChanged();
                    SJ.Utils.alert('已清除本学期学生名册与班级数据（共 ' + n + ' 条）', 'success');
                }, null, '清除学生名册与班级');
            } else if (key === 'headteacher') {
                var termCls = SJ.Dao.listByTerm(SJ.KEYS.CLASSES, term) || [];
                var assigned = termCls.filter(function (c) { return c && (c.headTeacher || c.headTeacherId); }).length;
                if (!assigned) { SJ.Utils.alert('当前学期尚未设置班主任，无需清除', 'info'); return; }
                SJ.Utils.confirm('确定清除当前学期（' + term + '）' + assigned + ' 个班级的班主任数据吗？清除后不可恢复。', function () {
                    var allCls = SJ.Dao.list(SJ.KEYS.CLASSES) || [];
                    var n = 0;
                    allCls.forEach(function (c) {
                        if (!sameTerm(c && c.term, term)) return;
                        if (c.headTeacher || c.headTeacherId) n++;
                        c.headTeacher = ''; c.headTeacherId = '';
                    });
                    SJ.Dao.save(SJ.KEYS.CLASSES, allCls);
                    afterDataChanged();
                    SJ.Utils.alert('已清除 ' + n + ' 个班级的班主任数据', 'success');
                }, null, '清除班主任分配');
            } else if (key === 'timetable') {
                var tt = (SJ.Dao.listByTerm(SJ.KEYS.SCHEDULE_TIMETABLE, term) || []).filter(function (t) {
                    return t && !t.fixedMeeting && !t.fixedLabor;
                });
                if (!tt.length) { SJ.Utils.alert('当前学期暂无课程表数据，无需清除', 'info'); return; }
                SJ.Utils.confirm('确定清除当前学期（' + term + '）已导入的 ' + tt.length + ' 条课程表数据吗？清除后不可恢复。', function () {
                    var all = SJ.Dao.list(SJ.KEYS.SCHEDULE_TIMETABLE) || [];
                    var remain = all.filter(function (t) { return !sameTerm(t && t.term, term); });
                    SJ.Dao.save(SJ.KEYS.SCHEDULE_TIMETABLE, remain);
                    afterDataChanged();
                    SJ.Utils.alert('已清除本学期课程表数据（' + (all.length - remain.length) + ' 条）', 'success');
                }, null, '清除课程表');
            }
        } catch (err) {
            SJ.Utils.alert('清除失败：' + ((err && err.message) || err), 'error');
        }
    }

    /* ========== 底栏：清除所有数据 ========== */
    function onClearAll() {
        if (!SJ.AdminGuard || typeof SJ.AdminGuard.pass !== 'function') return;
        if (!SJ.AdminGuard.pass('清除所有数据', this, 'click')) return;
        var doClear = function () {
            try {
                // 保留账号、登录态、学期与学校信息，其余业务数据（名单、课表、作息、值周等）全部清除
                var keep = ['sj_accounts', 'sj_admin', 'sj_login_flag', 'sj_login_user', 'sj_current_term', 'sj_terms', 'sj_school_info', 'sj_schema_version'];
                var removed = SJ.Store.clearBusinessData(keep, ['sj_layout_ensured_']);
                afterDataChanged();
                try { if (typeof window.__sjReboot === 'function') window.__sjReboot(); } catch (e2) { }
                SJ.Utils.alert('已清除 ' + removed + ' 张表的数据', 'success');
            } catch (e) {
                SJ.Utils.alert('清除失败：' + ((e && e.message) || e), 'error');
            }
        };
        var msg = '确定清除所有业务数据吗？\n教职工、学生与班级、课程表、作息时间、值周安排、周末留校等数据都会删除，此操作不可恢复！';
        if (SJ.Utils && typeof SJ.Utils.confirm === 'function') SJ.Utils.confirm(msg, doClear, null, '清除所有数据');
        else if (window.confirm(msg)) doClear();
    }

    SJ.onReady(function () {
        refreshEntryImportStatus();

        $(document)
            .off('click.rtEntryOpen', '#btn-entry-import')
            .on('click.rtEntryOpen', '#btn-entry-import', function () { showEntryImportModal(); refreshEntryImportStatus(); })
            .off('click.rtEntryGo', '.entry-import-go')
            .on('click.rtEntryGo', '.entry-import-go', onGo)
            .off('click.rtEntryClear', '.entry-import-clear')
            .on('click.rtEntryClear', '.entry-import-clear', onClear)
            .off('click.rtEntryClearAll', '#entryClearBtn')
            .on('click.rtEntryClearAll', '#entryClearBtn', onClearAll)
            .off('click.rtEntryRefresh', '#entryRefreshBtn')
            .on('click.rtEntryRefresh', '#entryRefreshBtn', function () {
                refreshEntryImportStatus();
                try { if (typeof window.__rtRefresh === 'function') window.__rtRefresh(); } catch (e) { }
            });

        $('#entryImportModal')
            .off('shown.bs.modal.rtEntry')
            .on('shown.bs.modal.rtEntry', function () { refreshEntryImportStatus(); });

        // 弹窗开着时保持计数同步（导入/清除/数据包导入后）
        setInterval(function () {
            var el = document.getElementById('entryImportModal');
            if (el && el.classList.contains('show')) refreshEntryImportStatus();
        }, 1500);

        SJ.ImportHub = SJ.ImportHub || {};
        SJ.ImportHub.refresh = refreshEntryImportStatus;
        SJ.ImportHub.afterDataChanged = afterDataChanged;
    });
})();
} catch (e) { console.warn('[数据导入] 初始化跳过', e); }

/* 数据中心快捷入口：顶栏「数据目录」按钮 */
$(document).on('click', '#btn-open-data-dir', function () {
    try {
        if (window.NativeBridge && typeof NativeBridge.openDataDir === 'function') NativeBridge.openDataDir();
        else if (window.SJ && SJ.Utils && SJ.Utils.toast) SJ.Utils.toast('请在桌面版中使用数据目录功能', 'info');
    } catch (e) {}
});
