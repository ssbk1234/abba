// Copyright (c) 2012 Thumbtack, Inc.

$(function() {
    // override default result colors for charts
    Abba.RESULT_COLORS = {
        neutral: '#B8B8B8',
        lose: '#B42647',
        win: '#26B43C'
    };

    var inputsView = new Abba.InputsView($('.inputs'), document.getElementById('hidden-iframe'));
    var presenter = new Abba.Presenter(Abba.Abba);
    presenter.bind(inputsView, $('.results'));

    // Initialize Excel upload functionality
    if (typeof ExcelUpload !== 'undefined') {
        var excelUploadHandler = new ExcelUpload.ExcelUploadHandler();
        excelUploadHandler.init(inputsView);
    }
});
