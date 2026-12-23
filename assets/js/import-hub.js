/**
 * ===================================================================
 * import-hub.js  实时教学运行 · 「一键导入全部」数据包面板 + 「导出当前数据」
 * ===================================================================
 * 顶栏「数据导入提示」的 5 个条目由 legacy-modals.js / legacy-import.js 负责；
 * 这里只提供：
 *   1) SJ.ImportHub.openPkgImport()  —— 在独立弹窗（#rtPkgModal）里挂载 data-package.js
 *      的数据包导入面板（选包 → 预览新增/更新 → 合并/覆盖导入），不再跳到账号弹窗；
 *   2) SJ.ImportHub.exportPkg()      —— 「📤 导出当前数据」：导出本系统数据包 .json，
 *      主系统「系统设置 → 子系统数据导入 → 导入实时教学数据包」可直接合并。
 * 数据包（主系统导出）一次带入大屏运行所需的全部数据集：
 *   课程表排课结果、作息时间、学科、年级、班级、学生、教职工、教师授课课程、
 *   周课时配置/模板、值周安排/设置、周末留校登记、住宿在住名单。
 * =================================================================== */
(function (g) {
    'use strict';
    var SJ = g.SJ;
    if (!SJ || !SJ.onReady) return;

    function ensurePkgModal() {
        if (document.getElementById('rtPkgModal')) return;
        var box = document.createElement('div');
        box.innerHTML =
            '<div class="modal fade" id="rtPkgModal" tabindex="-1" aria-labelledby="rtPkgModalTitle" aria-hidden="true">' +
              '<div class="modal-dialog modal-dialog-centered" style="max-width:720px;">' +
                '<div class="modal-content">' +
                  '<div class="modal-header">' +
                    '<h5 class="modal-title" id="rtPkgModalTitle">🔌 一键导入全部 · 数据包</h5>' +
                    '<button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="关闭"></button>' +
                  '</div>' +
                  '<div class="modal-body" id="rtPkgHost" style="max-height:72vh;overflow-y:auto;"></div>' +
                '</div>' +
              '</div>' +
            '</div>';
        while (box.firstChild) document.body.appendChild(box.firstChild);

        var modalEl = document.getElementById('rtPkgModal');
        modalEl.addEventListener('show.bs.modal', function () {
            var host = document.getElementById('rtPkgHost');
            if (!host || !SJ.DataPackage) return;
            SJ.DataPackage.mount('import', host, function () {
                var inst = g.bootstrap && g.bootstrap.Modal && g.bootstrap.Modal.getInstance(modalEl);
                if (inst) inst.hide();
            });
        });
        modalEl.addEventListener('hidden.bs.modal', function () {
            try { if (SJ.ImportHub && SJ.ImportHub.refresh) SJ.ImportHub.refresh(); } catch (e) { }
        });
    }

    /* 打开「一键导入全部」数据包面板：先收起数据导入提示，再显示数据包弹窗 */
    function openPkgImport() {
        ensurePkgModal();
        var pkgEl = document.getElementById('rtPkgModal');
        var entry = document.getElementById('entryImportModal');
        var b = g.bootstrap && g.bootstrap.Modal;
        function showPkg() { if (b) b.getOrCreateInstance(pkgEl).show(); }
        if (entry && b) {
            var em = b.getInstance(entry);
            if (em) { try { em.hide(); } catch (e) { } }
            // 弹窗淡出需要一点时间；若仍在过渡中 hide 被忽略，稍后再收一次
            setTimeout(function () {
                if (entry.classList.contains('show')) {
                    try { if (em) em.hide(); } catch (e) { }
                    setTimeout(showPkg, 380);
                } else {
                    showPkg();
                }
            }, 380);
        } else {
            showPkg();
        }
    }

    /* 导出当前数据：本系统数据包（sj-dept-package .json） */
    function exportPkg() {
        try {
            if (!SJ.DataPackage || typeof SJ.DataPackage.build !== 'function') {
                SJ.Utils.alert('导出功能不可用', 'error');
                return;
            }
            var pkg = SJ.DataPackage.build();
            if (!pkg.counts || !pkg.counts.datasets) {
                SJ.Utils.alert('系统暂无数据，不支持导出', 'warning');
                return;
            }
            var name = '实时教学运行管理系统_数据包_' + new Date().toISOString().slice(0, 10) + '.json';
            var txt = JSON.stringify(pkg, null, 2);
            var B = g.NativeBridge;
            if (B && typeof B.saveFileAs === 'function') {
                B.saveFileAs(name, new TextEncoder().encode(txt).buffer, '数据包').then(function (r) {
                    if (r && r.ok) {
                        if (SJ.Utils.exportDone) SJ.Utils.exportDone(name, r.path || '');
                        else if (SJ.Utils.alert) SJ.Utils.alert('数据包已导出：' + (r.path || name), 'success');
                        SJ.Utils.toast && SJ.Utils.toast('数据包已导出', 'success');
                    } else if (r && !r.canceled) {
                        SJ.Utils.alert((r && r.msg) || '导出失败', 'error');
                    }
                });
            } else {
                var blob = new Blob([txt], { type: 'application/json' });
                var a = document.createElement('a');
                a.href = URL.createObjectURL(blob);
                a.download = name;
                document.body.appendChild(a);
                a.click();
                setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
                SJ.Utils.toast && SJ.Utils.toast('数据包已导出', 'success');
            }
        } catch (e) {
            SJ.Utils.alert('导出失败：' + ((e && e.message) || e), 'error');
        }
    }

    SJ.onReady(function () {
        $(document)
            .off('click.rtEntryExport', '#entryExportBtn')
            .on('click.rtEntryExport', '#entryExportBtn', exportPkg);
        SJ.ImportHub = SJ.ImportHub || {};
        SJ.ImportHub.openPkgImport = openPkgImport;
        SJ.ImportHub.exportPkg = exportPkg;
    });
})(window);
