/* 实时教学运行 · 顶栏「数据导入提示」弹窗（结构与旧版实时教学运行一致）
   条目：教职工名册 / 学生名册 + 班级 / 班主任管理 / 课程表 / 一键导入全部（数据包）
   底栏：清除所有数据 / 导出当前数据 / 刷新状态 / 确定 */
(function () {
    'use strict';
    var IMPORT_HTML = [
'<div class="modal fade" id="entryImportModal" tabindex="-1" aria-labelledby="entryImportModalTitle" aria-hidden="true">',
'  <div class="modal-dialog modal-dialog-centered" style="max-width: 460px;">',
'    <div class="modal-content">',
'      <div class="modal-header">',
'        <h5 class="modal-title" id="entryImportModalTitle">📥 数据导入提示</h5>',
'        <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="关闭"></button>',
'      </div>',
'      <div class="modal-body">',
'        <p class="entry-import-tip">选择 Excel 文件，导入对应数据。</p>',
'        <div class="entry-import-item">',
'          <div class="entry-import-icon">👨‍🏫</div>',
'          <div style="flex:1;min-width:0;">',
'            <div class="entry-import-name">教职工名册</div>',
'            <div class="entry-import-status" data-status="teacher">尚未导入</div>',
'          </div>',
'          <button type="button" class="btn btn-outline-danger btn-sm entry-import-clear" data-clear="teacher">清除</button>',
'          <button type="button" class="btn btn-primary btn-sm entry-import-go" data-type="teacher">导入</button>',
'        </div>',
'        <div class="entry-import-item">',
'          <div class="entry-import-icon">🎓</div>',
'          <div style="flex:1;min-width:0;">',
'            <div class="entry-import-name">学生名册 + 班级</div>',
'            <div class="entry-import-status" data-status="student">尚未导入</div>',
'          </div>',
'          <button type="button" class="btn btn-outline-danger btn-sm entry-import-clear" data-clear="student">清除</button>',
'          <button type="button" class="btn btn-primary btn-sm entry-import-go" data-type="student">导入</button>',
'        </div>',
'        <div class="entry-import-item">',
'          <div class="entry-import-icon">🧑‍🏫</div>',
'          <div style="flex:1;min-width:0;">',
'            <div class="entry-import-name">班主任管理</div>',
'            <div class="entry-import-status" data-status="headteacher">尚未导入</div>',
'          </div>',
'          <button type="button" class="btn btn-outline-danger btn-sm entry-import-clear" data-clear="headteacher">清除</button>',
'          <button type="button" class="btn btn-primary btn-sm entry-import-go" data-type="headteacher">导入</button>',
'        </div>',
'        <div class="entry-import-item">',
'          <div class="entry-import-icon">📆</div>',
'          <div style="flex:1;min-width:0;">',
'            <div class="entry-import-name">课程表</div>',
'            <div class="entry-import-status" data-status="timetable">尚未导入</div>',
'          </div>',
'          <button type="button" class="btn btn-outline-danger btn-sm entry-import-clear" data-clear="timetable">清除</button>',
'          <button type="button" class="btn btn-primary btn-sm entry-import-go" data-type="timetable">导入</button>',
'        </div>',
'        <div class="entry-import-item">',
'          <div class="entry-import-icon">🔌</div>',
'          <div style="flex:1;min-width:0;">',
'            <div class="entry-import-name">一键导入全部</div>',
'            <div class="entry-import-status" data-status="all">尚未导入</div>',
'          </div>',
'          <button type="button" class="btn btn-success btn-sm entry-import-go" data-type="all">导入</button>',
'        </div>',
'        <div class="entry-import-hint">大屏按「作息时间 + 课表」实时运行：课表 → 上课中 / 空闲 / 全天矩阵 / 各班进度；教职工、学生名册 → 任课教师与班级人数。主系统新版大屏的<b>作息时间</b>、<b>值周安排</b>、<b>周末留校登记</b>随「一键导入全部」的数据包带入（作息也可在大屏工具栏「设置作息时间」调整）。</div>',
'      </div>',
'      <div class="modal-footer">',
'        <button type="button" class="btn btn-outline-danger btn-sm" id="entryClearBtn" style="border-radius:8px;">🗑 清除所有数据</button>',
'        <button type="button" class="btn btn-light btn-sm" id="entryExportBtn">📤 导出当前数据</button>',
'        <button type="button" class="btn btn-outline-secondary btn-sm" id="entryRefreshBtn">🔄 刷新状态</button>',
'        <button type="button" class="btn btn-primary btn-sm" data-bs-dismiss="modal">确定</button>',
'      </div>',
'    </div>',
'  </div>',
'</div>'
    ].join('\n');

    var NOTICE_HTML = [
'<div class="modal fade" id="officeNoticeModal" tabindex="-1" data-bs-backdrop="static">',
'  <div class="modal-dialog modal-lg">',
'    <div class="modal-content">',
'      <div class="modal-header">',
'        <h5 class="modal-title">重要事件横幅提醒</h5>',
'        <button type="button" class="btn-close" data-bs-dismiss="modal"></button>',
'      </div>',
'      <div class="modal-body">',
'        <div class="d-flex justify-content-between align-items-center mb-2">',
'          <label class="form-label mb-0">提醒事件列表</label>',
'          <button type="button" class="btn btn-outline-primary btn-sm" id="officeNoticeNew">＋ 新增事件</button>',
'        </div>',
'        <div id="officeNoticeList" style="max-height:210px;overflow-y:auto;"></div>',
'        <hr>',
'        <h6 id="officeNoticeFormTitle" class="mb-3">新增事件</h6>',
'        <div class="mb-3">',
'          <label class="form-label">事件内容</label>',
'          <textarea class="form-control" id="officeNoticeContent" rows="3" maxlength="500" placeholder="请输入需要提醒完成的事项"></textarea>',
'        </div>',
'        <div class="row g-3">',
'          <div class="col-md-6">',
'            <label class="form-label">开始日期</label>',
'            <input type="date" class="form-control" id="officeNoticeDate">',
'          </div>',
'          <div class="col-md-6">',
'            <label class="form-label">开始时间</label>',
'            <input type="time" class="form-control" id="officeNoticeTime">',
'          </div>',
'          <div class="col-md-6">',
'            <label class="form-label">提醒类型</label>',
'            <select class="form-select" id="officeNoticeType">',
'              <option value="info">普通提示</option>',
'              <option value="warning">重要提醒</option>',
'              <option value="danger">紧急提醒</option>',
'            </select>',
'          </div>',
'          <div class="col-md-6">',
'            <label class="form-label">完成时限（天）</label>',
'            <input type="number" class="form-control" id="officeNoticeDays" min="1" max="365" step="1" value="3">',
'          </div>',
'        </div>',
'        <div class="form-text mt-2">从开始日期和时间起计算，例如填写3天，表示该事件须在3天内完成。</div>',
'        <div class="alert alert-light border mt-3 mb-0 py-2" id="officeNoticeDeadlineHint" style="font-size:13px;"></div>',
'      </div>',
'      <div class="modal-footer">',
'        <button type="button" class="btn btn-outline-danger me-auto" id="officeNoticeClear">清除</button>',
'        <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">完成</button>',
'        <button type="button" class="btn btn-primary" id="officeNoticeSave">保存事件</button>',
'      </div>',
'    </div>',
'  </div>',
'</div>'
    ].join('\n');

    function inject() {
        if (!document.getElementById('entryImportModal')) {
            var box1 = document.createElement('div');
            box1.innerHTML = IMPORT_HTML;
            while (box1.firstChild) document.body.appendChild(box1.firstChild);
        }
        if (!document.getElementById('officeNoticeModal')) {
            var box2 = document.createElement('div');
            box2.innerHTML = NOTICE_HTML;
            while (box2.firstChild) document.body.appendChild(box2.firstChild);
        }
    }
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', inject);
    else inject();
})();


/* 全局提示/确认（补回旧版被忽略的内联定义） */
(function () {
    'use strict';
    if (typeof window._sysAlert !== 'function') {
        window._sysAlert = function (msg) {
            try { if (window.SJ && SJ.Utils && SJ.Utils.alert) { SJ.Utils.alert(msg, 'error'); return; } } catch (e) { }
            window.alert(msg);
        };
    }
    if (typeof window.askConfirm !== 'function') {
        window.askConfirm = function (msg, title) {
            try {
                if (window.SJ && SJ.Utils && SJ.Utils.confirm) {
                    return new Promise(function (resolve) {
                        SJ.Utils.confirm(msg, function () { resolve(true); }, function () { resolve(false); }, title);
                    });
                }
            } catch (e) { }
            return Promise.resolve(window.confirm(msg));
        };
    }
})();
