/** 教学常规：与「教学成效」同一套评分页，只是考核类别不同（见 teacher-eval-common.js） */
SJ.onReady(function () {
    SJ.TeacherEvalPage.mount({
        key: 'routine',
        navKey: 'evalRoutine',
        title: '教学常规',
        category: '教学常规',
        breadcrumb: '系统首页 / 教务处 / 教学常规',
        intro: '教学常规考核项：备课教案、作业布置批改、同步指导同步度。'
    });
});
