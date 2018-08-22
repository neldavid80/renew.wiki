<script src="/Style%20Library/JQuery/jquery.toast.min.js"></script>	
<link rel="stylesheet" href="/Style%20Library/Styles/jquery.toast.min.css"></link>
<script src="/_layouts/15/SP.Runtime.js"></script>
<script src="/_layouts/15/SP.js"></script>
<script src="/_layouts/15/SP.UserProfiles.js"></script>
<script language='javascript' type='text/javascript'>
SP.SOD.executeFunc('SP.js', 'SP.ClientContext', function() {
   // Funciòn que asegura que el PeopleManager esté disponible.
   SP.SOD.executeFunc('userprofile', 'SP.UserProfiles.PeopleManager', function() {

            var clientContext = new SP.ClientContext.get_current();
            var peopleManager = new SP.UserProfiles.PeopleManager(clientContext);

            // Obtiene las propiedades del usuario actual del Servicio de Sincorinzaciòn de perfiles de usuarios de SharePoint.
            // Se declara el objeto PersonProperties para el usuario actual, se usa el getMyProperties method.
            personProperties = peopleManager.getMyProperties();

            // Cargue del objeto PersonProperties.
            clientContext.load(personProperties);
			
			//Se ejecuta la consulta y la solicitud.
			clientContext.executeQueryAsync(onRequestOk, onRequestError);
			
			//Esta función se ejecuta si la llamada a executeQueryAsync tiene éxito.
			function onRequestOk() {
			
			// Se crean la o las variables para obtener una propiedad directamente del objeto PersonProperties del Servicio de Sincorinzaciòn de perfiles de usuarios de SharePoint. Para obtener más propiedades ir a la url: https://msdn.microsoft.com/en-us/library/office/jj679700.aspx
			var messageTextCumpleUP = personProperties.get_userProfileProperties()['SPS-Birthday'];
			var datopwdlastset = personProperties.get_userProfileProperties()['pwdLastSet'];
			
			//Funcion daysBetween la cual permite obtener el númenro de dias entre dos fechas y convierte los valores en formato fecha dd/mm/aaaa 
			function daysBetween(date1, date2){   if (date1.indexOf("-") != -1) { date1 = date1.split("-"); } else if (date1.indexOf("/") != -1) { date1 = date1.split("/"); } else { return 0; }   if (date2.indexOf("-") != -1) { date2 = date2.split("-"); } else if (date2.indexOf("/") != -1) { date2 = date2.split("/"); } else { return 0; }   if (parseInt(date1[0], 10) >= 1000) {       var sDate = new Date(date1[0]+"/"+date1[1]+"/"+date1[2]);   } else if (parseInt(date1[2], 10) >= 1000) {       var sDate = new Date(date1[2]+"/"+date1[1]+"/"+date1[0]);   } else {       return 0;   }   if (parseInt(date2[0], 10) >= 1000) {       var eDate = new Date(date2[0]+"/"+date2[1]+"/"+date2[2]);   } else if (parseInt(date2[2], 10) >= 1000) {       var eDate = new Date(date2[2]+"/"+date2[1]+"/"+date2[0]);   } else {       return 0;   }   var one_day = 1000*60*60*24;   var daysApart = Math.abs(Math.ceil((sDate.getTime()-eDate.getTime())/one_day));   return daysApart;}
					
			// Se realiza la creación de la variable d que corresponde al campo que importa la propiedad que contienes el atributo pwdLastSetdel del Directorio Activo a travez del Servicio de Sincorinzaciòn de perfiles de usuarios de SharePoint.  	
			// Explicacion para convertir el valor del dato del atributo pwdlastset https://docs.microsoft.com/es-es/windows/desktop/ADSchema/a-pwdlastset
			//var d = new Date(131789264900000000 / 10000 - 11644473600000);
			var d = new Date(datopwdlastset / 10000 - 11644473600000);

			
			// Sobre la la variable d se agregan la cantidad de dias para realizar el calculo.
			d.setDate(d.getDate() + 20);
			var f1dd = d.getDate();
			var f1mm = d.getMonth()+1; 
			var f1yyyy = d.getFullYear();
			
			// Se define la fecha1			
			fecha1 = f1dd + '-' + f1mm + '-' + f1yyyy;
			
			// Se realiza la creación de la varibale e que corresponde al dia actual
			var e = new Date();
			var f2dd = e.getDate();
			var f2mm = e.getMonth()+1; 
			var f2yyyy = e.getFullYear();
			
			// Se define la fecha2
			fecha2 = f2dd + '-' + f2mm + '-' + f2yyyy;
						
			// se realiza el llamdo a la funcion daysBetween para identificar la diferencia en dias entre la fecha1 y fecha2
			var resultde =  daysBetween(fecha1, fecha2);											
			// Se realiza la validación para evaluar la condición 			
			if (resultde > 0 && resultde <= 20){
						
			clientContext.executeQueryAsync(onRequestSuccess, onRequestFail);

            // Esta función se ejecuta si la llamada a executeQueryAsync tiene éxito.
            function onRequestSuccess() {

				// Se crean las variables para obtener una propiedad directamente del objeto PersonProperties del Servicio de Sincorinzaciòn de perfiles de usuarios de Sharepoint que sincroniza con el Directorio Activo. Para más propiedades ir a https://msdn.microsoft.com/en-us/library/office/jj679700.aspx
				var messageTextOffice = personProperties.get_userProfileProperties()['Office'];
				var messageTextNombre = personProperties.get_userProfileProperties()['PreferredName'];
				// Se crea el id para llamarlo en el Div del documento.
				//document.getElementById("UserProfileoff").innerHTML = "Me encuentro en: " + messageTextOffice;
				document.getElementById("Fechadate1").innerHTML = "Cambiar antes del: " + fecha1;
				document.getElementById("Fechadate2").innerHTML = "El dia de hoy es: " + fecha2;
				document.getElementById("Cumple").innerHTML = "Mi cumple es: " + messageTextCumpleUP;
				document.getElementById("UserProfilenom").innerHTML = "<strong>Se recomienda cambiar la contrase&ntilde;a</strong>";
				document.getElementById("Fechadate3").innerHTML = messageTextNombre + " la contrase&ntilde;a expirar&aacute; en: " + resultde + " d&iacute;as.";
				document.getElementById("mensaje").innerHTML = "Para cambiar la contrase&ntilde;a, presione Ctrl+Alt+Supr y luego haz clic en &quot;Cambiar una contrase&ntilde;a&quot;.";
				document.getElementById("fechacontrasena").innerHTML = datopwdlastset;
            }

            // Esta función se ejecuta si la llamada executeQueryAsync falla.
                function onRequestFail(sender, args) {
                document.getElementById("UserProfilenom").innerHTML = (args.get_message());               
                //document.getElementById("UserProfilenom").innerHTML = "Intentalo mas tarde ha habido un iconveniente por nuestro lado";
            }
		    // Se realiza el llamado a la función para mostrar la información en pantalla https://kamranahmed.info/toast#quick-demos
			$.toast({
		    heading: '<a><div id="UserProfilenom"></div></a>',
		    text: '<a><div id="Fechadate3"></div></a><a><div id="mensaje"></div></a><a><div id="Fechadate1"></div></a><a><div id="Fechadate2"></div></a><a><div id="Cumple"></div></a><a><div id="fechacontrasena"></div></a>',
		    showHideTransition: 'fade', // parametro para identificar eel efecto de previsualizaciòn del toast.
		    position: 'mid-center', // parametro para identificar la ubicación del toast en la pantalla.
		    bgColor: '#C11731', // parametro para ajustar el color de fondo del toast.
		    hideAfter: 13000  // parametro para identificar el tiempo de visualizción del toast.
			})	
			}
			else {
			alert(datopwdlastset);
			}									
            }
            // Esta función se ejecuta si la llamada executeQueryAsync falla.
                function onRequestError(sender, args) {
                document.getElementById("UserProfilenom").innerHTML = (args.get_message());
                //document.getElementById("UserProfilenom").innerHTML = "Intentalo mas tarde ha habido un iconveniente por nuestro lado";
            }				
   });
});
</script>