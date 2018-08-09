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

            // Obtener las propiedades de usuario.
            // Para obtener el objeto PersonProperties para el usuario actual, use el getMyProperties method.
            personProperties = peopleManager.getMyProperties();

            // Cargue el objeto PersonProperties
            clientContext.load(personProperties);
			
			var d = new Date();
			d.setDate(d.getDate() + 1);
			var e = new Date();
			var resultde =  (d.getDate() - e.getDate());
											
			if (resultde > 0){
			
			if (d.getDate() > resultde){
				
			//envíe la solicitud.
			clientContext.executeQueryAsync(onRequestSuccess, onRequestFail);

            // Esta función se ejecuta si la llamada a executeQueryAsync tiene éxito.
            function onRequestSuccess() {

                // Obtener una propiedad directamente del objeto PersonProperties. Para más propiedades ir a https://msdn.microsoft.com/en-us/library/office/jj679700.aspx
                var messageTextOffice = personProperties.get_userProfileProperties()['Office'];
                var messageTextNombre = personProperties.get_userProfileProperties()['PreferredName'];

				// Crear el id para llamarlo en el Div
				document.getElementById("UserProfileoff").innerHTML = "Me encuentro en: " + messageTextOffice;
				document.getElementById("UserProfilenom").innerHTML = messageTextNombre;
				document.getElementById("Fechadate1").innerHTML = "El dia siguiente es: " + d.getDate();
				document.getElementById("Fechadate2").innerHTML = "El dia de hoy es: " + e.getDate();
				document.getElementById("Fechadate3").innerHTML = "La diferencia es: " + resultde;				
            }

            // Esta función se ejecuta si la llamada executeQueryAsync falla.
                function onRequestFail(sender, args) {
                // document.getElementById("UserProfile").innerHTML = (args.get_message());
                document.getElementById("UserProfileoff").innerHTML = "Intentalo mas tarde ha habido un iconveniente por nuestro lado";
                document.getElementById("UserProfilenom").innerHTML = "Intentalo mas tarde ha habido un iconveniente por nuestro lado";
            }
		    $.toast({
		    heading: '<a><div id="UserProfilenom"></div></a><a><div id="Fechadate1"></div></a><a><div id="Fechadate2"></div></a><a><div id="Fechadate3"></div></a>',
		    text: '<a><div id="UserProfileoff"></div></a>',
		    showHideTransition: 'slide',
		    position: 'mid-center',
		    bgColor: '#C11731',
		    hideAfter: 8000
			})				
			}	
			}
			else {
			alert('No debe informar nada');
			}		   			
   });
});
</script>