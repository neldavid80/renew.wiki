<script src="/Style%20Library/JQuery/jquery.toast.min.js"></script>	
<link rel="stylesheet" href="/Style%20Library/Styles/jquery.toast.min.css"></link>
<script src="/_layouts/15/SP.Runtime.js"></script>
<script src="/_layouts/15/SP.js"></script>
<script src="/_layouts/15/SP.UserProfiles.js"></script>
<script language='javascript' type='text/javascript'>
SP.SOD.executeFunc('SP.js', 'SP.ClientContext', function() {
   // Asegúrarse de que PeopleManager esté disponible 
   SP.SOD.executeFunc('userprofile', 'SP.UserProfiles.PeopleManager', function() {

            var clientContext = new SP.ClientContext.get_current();
            var peopleManager = new SP.UserProfiles.PeopleManager(clientContext);

            // Obtener las propiedades de usuario del Servicio de Sincorinzaciòn de perfiles de usuarios de Sharepoint que sincroniza con el Directorio Activo.
            // Se declara el objeto PersonProperties para el usuario actual, use el getMyProperties method.
            personProperties = peopleManager.getMyProperties();

            // Cargue del objeto PersonProperties
            clientContext.load(personProperties);
			
			//Se envíe la solicitud.
			clientContext.executeQueryAsync(onRequestOk, onRequestError);
			
			function onRequestOk() {

			// Se crean las variables para obtener una propiedad directamente del objeto PersonProperties del Servicio de Sincorinzaciòn de perfiles de usuarios de Sharepoint que sincroniza con el Directorio Activo. Para más propiedades ir a https://msdn.microsoft.com/en-us/library/office/jj679700.aspx
			var messageTextCumple = personProperties.get_userProfileProperties()['SPS-Birthday'];
			// Crear el id para llamarlo en el Div
			//document.getElementById("Cumple").innerHTML = "Mi cumple es: " + messageTextCumple;	
				
			// Se realiza la creación de la variable d que corresponde al campo que se asignara la ultima fecha en que el usuario cambio en formato de dias 
			var d = new Date(messageTextCumple);
			// Sobre la la variable d se agregan la cantidad de dias
			d.setDate(d.getDate() + 6);
			// Se realiza la creación de la varibale e que corresponde al dia actual
			var e = new Date();
			// se realiza la operación arimetica de restar para identificar la diferencia de dias entre la variable d y e
			var resultde =  (d.getDate() - e.getDate());
											
			// Se realiza la validación para evaluar la condición 
			
			if (resultde > 0 && resultde <= 1){
			
			if (d.getDate() > resultde){
				
			//Se envíe la solicitud.
			clientContext.executeQueryAsync(onRequestSuccess, onRequestFail);

            // Esta función se ejecuta si la llamada a executeQueryAsync tiene éxito.
            function onRequestSuccess() {

				// Se crean las variables para obtener una propiedad directamente del objeto PersonProperties del Servicio de Sincorinzaciòn de perfiles de usuarios de Sharepoint que sincroniza con el Directorio Activo. Para más propiedades ir a https://msdn.microsoft.com/en-us/library/office/jj679700.aspx
				var messageTextOffice = personProperties.get_userProfileProperties()['Office'];
				var messageTextNombre = personProperties.get_userProfileProperties()['PreferredName'];
				// Crear el id para llamarlo en el Div
				document.getElementById("UserProfileoff").innerHTML = "Me encuentro en: " + messageTextOffice;
				document.getElementById("UserProfilenom").innerHTML = messageTextNombre;
				document.getElementById("Fechadate1").innerHTML = "El dia siguiente es: " + d.getDate();
				document.getElementById("Fechadate2").innerHTML = "El dia de hoy es: " + e.getDate();
				document.getElementById("Fechadate3").innerHTML = "La diferencia es: " + resultde;
				document.getElementById("Cumple").innerHTML = "Mi cumple es: " + messageTextCumple;
            }

            // Esta función se ejecuta si la llamada executeQueryAsync falla.
                function onRequestFail(sender, args) {
                // document.getElementById("UserProfile").innerHTML = (args.get_message());
                document.getElementById("UserProfileoff").innerHTML = "Intentalo mas tarde ha habido un iconveniente por nuestro lado";
                document.getElementById("UserProfilenom").innerHTML = "Intentalo mas tarde ha habido un iconveniente por nuestro lado";
            }
		    // Se realiza el llamado a la función para mostrar la información en pantalla 
			$.toast({
		    heading: '<a><div id="UserProfilenom"></div></a><a><div id="Fechadate1"></div></a><a><div id="Fechadate2"></div></a><a><div id="Fechadate3"></div></a><a><div id="Cumple"></div></a>',
		    text: '<a><div id="UserProfileoff"></div></a>',
		    showHideTransition: 'slide',
		    position: 'mid-center',
		    bgColor: '#C11731',
		    hideAfter: 8000
			})				
			}	
			}
			else {
			alert(resultde);
			}									
            }
            // Esta función se ejecuta si la llamada executeQueryAsync falla.
                function onRequestError(sender, args) {
                // document.getElementById("UserProfile").innerHTML = (args.get_message());
                document.getElementById("UserProfileoff").innerHTML = "Intentalo mas tarde ha habido un iconveniente por nuestro lado";
            }				
   });
});
</script>