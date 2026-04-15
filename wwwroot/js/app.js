window.phoneFinder = {
    selectFile: function () {
        return new Promise(function (resolve, reject) {
            var input = document.createElement('input');
            input.type = 'file';
            input.accept = '.txt,.xlsx,.docx';

            input.onchange = function () {
                var file = input.files[0];
                if (!file) {
                    resolve(null);
                    return;
                }

                var reader = new FileReader();
                reader.onload = function (e) {
                    var base64 = e.target.result.split(',')[1];
                    resolve({
                        fileName: file.name,
                        base64Content: base64
                    });
                };
                reader.onerror = function () {
                    reject(new Error('Ошибка чтения файла'));
                };
                reader.readAsDataURL(file);
            };

            input.oncancel = function () {
                resolve(null);
            };

            input.click();
        });
    },

    saveFile: function (fileName, base64Content, contentType) {
        var link = document.createElement('a');
        link.download = fileName;
        link.href = 'data:' + contentType + ';base64,' + base64Content;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
    }
};
