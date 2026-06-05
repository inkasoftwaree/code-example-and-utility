(function (login) {
    var validator;
    var form;
    var submitButton;

    //login.enterOkay2 = function (e) {
    //    let code = e.keyCode || e.which;
    //    if (code === 13) {
    //        e.preventDefault();
    //        login.enterOkay();
    //    }
    //};

    var handleForm = (d, e) => {
        submitButton.start();       
        if (validator.valid()) {
            appendJson(form);
            form.submit();
        } else {
            e.preventDefault();
            //submitButton.setAttribute("state-progress", "end");
            submitButton.end();
            Swal.fire({
                text: "Lo sentimos, parece que se han detectado algunos errores. Vuelve a intentarlo.",
                icon: "error",
                buttonsStyling: false,
                confirmButtonText: "Ok",
                customClass: {
                    confirmButton: "btn btn-primary"
                }
            });
        }
    };

    login.init = function () {
        form = _("#FrmLogin")[0];
        submitButton = _("#BtnEnterLogin", form).on("click", handleForm)[0];
        validator = new MzValidateForm(form);        
        //_( .on("click", submitButton, handleForm)
        //submitButton.addEventListener("click", handleForm);
        
    };



}(window.login = window.login || {}));




(function (signup) {
    var validator;
    var form;
    var submitButton;

    //login.enterOkay2 = function (e) {
    //    let code = e.keyCode || e.which;
    //    if (code === 13) {
    //        e.preventDefault();
    //        login.enterOkay();
    //    }
    //};

    var handleForm = (d, e) => {
        submitButton.start();
        if (validator.valid()) {
            appendJson(form);
            form.submit();
        } else {
            e.preventDefault();
            //submitButton.setAttribute("state-progress", "end");
            submitButton.end();
            Swal.fire({
                text: "Lo sentimos, parece que se han detectado algunos errores. Vuelve a intentarlo.",
                icon: "error",
                buttonsStyling: false,
                confirmButtonText: "Ok",
                customClass: {
                    confirmButton: "btn btn-primary"
                }
            });
        }
    };

    signup.init = function () {
        form = _("#FrmSignUp")[0];
        submitButton = _("#BtnEnterSignUp", form).on("click", handleForm)[0];
        validator = new MzValidateForm(form);
        //_( .on("click", submitButton, handleForm)
        //submitButton.addEventListener("click", handleForm);

    };



}(window.signup = window.signup || {}));





(function (resetPassword) {
    var validator;
    var form;
    var submitButton;

    //login.enterOkay2 = function (e) {
    //    let code = e.keyCode || e.which;
    //    if (code === 13) {
    //        e.preventDefault();
    //        login.enterOkay();
    //    }
    //};

    var handleForm = (d, e) => {
        submitButton.start();
        if (validator.valid()) {
            appendJson(form);
            form.submit();
        } else {
            e.preventDefault();
            //submitButton.setAttribute("state-progress", "end");
            submitButton.end();
            Swal.fire({
                text: "Lo sentimos, parece que se han detectado algunos errores. Vuelve a intentarlo.",
                icon: "error",
                buttonsStyling: false,
                confirmButtonText: "Ok",
                customClass: {
                    confirmButton: "btn btn-primary"
                }
            });
        }
    };

    resetPassword.init = function () {
        form = _("#FrmResetPassword")[0];
        submitButton = _("#BtnEnterResetPassword", form).on("click", handleForm)[0];
        validator = new MzValidateForm(form);
        //_( .on("click", submitButton, handleForm)
        //submitButton.addEventListener("click", handleForm);

    };



}(window.resetPassword = window.resetPassword || {}));