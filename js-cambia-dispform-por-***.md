<script>
ExecuteOrDelayUntilBodyLoaded(hidefield);
function hidefield(){
var x = document.getElementById("SPFieldText");
var y = document.getElementsByClassName('ms-formbody');
for(var i=0;i<y.length;i++){
y[i].innerText= "******";
}
}
</script>