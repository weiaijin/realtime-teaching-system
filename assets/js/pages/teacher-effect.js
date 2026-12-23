/** 教学成效：与「教学常规」同一套评分页，只是考核类别不同（见 teacher-eval-common.js） */
SJ.onReady(function () {
    SJ.TeacherEvalPage.mount({
        key: 'effect',
        navKey: 'evalEffect',
        title: '教学成效',
        category: '教学成效',
        breadcrumb: '系统首页 / 教务处 / 教学成效',
        intro: '教学成效考核项：学情达成情况、学生进步转化、学科培优成果。'
    });
});
