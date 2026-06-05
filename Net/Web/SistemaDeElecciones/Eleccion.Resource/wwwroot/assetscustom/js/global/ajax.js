"use strict";

let serializeParamAjax = function (obj, prefix) {
    var str = [],
        p;
    for (p in obj) {
        if (obj.hasOwnProperty(p)) {
            //var k = prefix ? prefix + "[" + p + "]" : p,
            var k = prefix ? prefix + "." + p : p,
                v = obj[p];
            str.push((v !== null && typeof v === "object") ?
                serializeParamAjax(v, k) :
                encodeURIComponent(k) + "=" + encodeURIComponent(v));
        }
    }
    return str.join("&");
}

var MzAjax = async (url, defaultOption, customOption) => {

    let config = extend(true, defaultOption, customOption);
    /*Begin: Remove null or undefinid*/
    //config.d = cleanD(config.d);
    /*End: ...*/

    let token = null;

    let error = undefined;
    if (url === null) {
        error = new Error("Url not found");
    }

    if (config.ws === false) {
        config.local = true,
            config.anonymous = true;
    }

    let param = serializeParamAjax(config.d);

    if (config.local === true) {
        if (config.method === mz.ajax.method.get) {
            //url = mzlocation.getPath() + url + "?" + new URLSearchParams(config.d);     
            url = mzlocation.getPath() + url + "?" + param;            
        } else if (config.method === mz.ajax.method.post) {
            url = mzlocation.getPath() + url + "?";
        }
    } else {
        if (config.method === mz.ajax.method.get) {
            //url = await MzGetUrl(config.ws) + url + "?" + new URLSearchParams(config.d);
            url = await MzGetUrl(config.ws) + url + "?" + param;
        } else if (config.method === mz.ajax.method.post) {
            url = await MzGetUrl(config.ws) + url;
        }
    }

    if (config.anonymous === false) {
        token = await MzGetToken();
    }

    if (config.cache === false) {
        url = url + ((/\?/).test(url) ? "&" : "?") + (new Date()).getTime();
    }

    return new Promise((resolve, reject) => {
        if (error) {
            reject(error);
        } else {
            var xhr = new XMLHttpRequest();
            xhr.addEventListener('loadstart', function () {
                startAjax();
                if (config.button) {
                    config.button.start();
                }
            });

            xhr.addEventListener('load', function () {

                if (this.status >= 200 && this.status < 300) {
                    debugger
                    let data = this.response;
                    //data.Filter = data;
                    ///*Begin: page number*/
                    //if (config.ctn) {
                    //    data = extend(true, data, config.ctn.pageActive());
                    //    data.Filter = extend(true, data, config.ctn.pageActive())
                    //}
                    ///*End: #...*/
                    /*Begin: new record*/
                    if (this.status === 201) {
                        data.IdEstadoPagina = mz.estadoPagina.Edicion;
                    }
                    /*End: #...*/
                    resolve(data);
                    
                } else {
                    // Client errors (400–499)
                    mensajeAjax(jsonParse(this.response));
                    if (this.status >= 400 && this.status <= 499) {
                        reject(jsonParse(this.response));
                    } else {
                        reject(jsonParse(this.response));
                    }
                    
                }
            });

            xhr.addEventListener('loadend', function () {
                endAjax();
                if (config.button) {
                    config.button.end();
                }
            });
            xhr.addEventListener('progress', function () {

            });

            xhr.addEventListener('error', function () {
                reject(jsonParse(this.response));
                mensajeAjax(jsonParse(this.response));
                //reject(jsonParse(this.responseText));
                //mensajeAjax(jsonParse(this.responseText));
            });

            xhr.addEventListener('abort', function () {

            });

            xhr.open(config.method, url);
            if (config.anonymous === false) {
                xhr.setRequestHeader('Authorization', 'Bearer ' + token.NoToken);
            }
            xhr.setRequestHeader('X-Requested-With', 'XMLHttpRequest');

            if (config.formData === false) {
                xhr.setRequestHeader("Content-Type", "application/json");
            }
            xhr.responseType = config.responseType;

            if (config.method === mz.ajax.method.get) {
                xhr.send();
            }
            else if (config.method === mz.ajax.method.post) {
                if (config.formData === false) {
                    xhr.send(JSON.stringify(config.d));
                } else {
                    xhr.send(config.d);
                }
            }
        }

    });

};

var MzGetToken = async () => {

    let get = async () => {
        let result = await getV('AccountApi/GetToken', { local: true, responseType: mz.ajax.responseType.json });
        if (result) {
            localStorage.setItem('mzToken', JSON.stringify(result))
            return result;
        }
    }


    let token = localStorage.getItem('mzToken');
    if (token) {
        token = JSON.parse(token);

        //var exp = 1534820211 * 1000;

        //let FeUtcExpiration = new Date(parseInt(('' + token.FeUtcExpiration) + '000') - (mz.Seguridad.totalMinuteExtraToken * 60000));

        let FeExpiration = new Date(parseInt(token.FeExpiration) * 1000);
        let FeNow = new Date();
        let FeUtcNow = Date.UTC(FeNow.getUTCFullYear(), FeNow.getUTCMonth(), FeNow.getUTCDate(),
            FeNow.getUTCHours(), FeNow.getUTCMinutes(), FeNow.getUTCSeconds());
        FeUtcNow = new Date(FeUtcNow);

        if (FeUtcNow > FeExpiration) {
            return await get();
        } else {
            return token;
        }
    } else {
        return await get();
    }




};

var MzGetUrl = async key => {
    let url = localStorage.getItem(key);
    if (url) {
        return url;
    } else {
        let result = await getV('AccountApi/GetAllUrlServicio', { local: true, responseType: mz.ajax.responseType.json });
        if (result) {
            result.forEach(item => {
                //let key2 = item.CoModulo < 0 ? 'x' + Math.abs(item.CoModulo).toString() : item.CoModulo.toString();
                //let key2 = item.CoModulo.toString();
                localStorage.setItem('api' + item.NoModulo, item.NoUrlWebApi);
                //localStorage.setItem('web' + key2, item.NoUrlWeb);
            });
        }
        return MzGetUrl(key);
    }
};
