function addMarks(value){

    if(value === null || value === undefined || value === ""){
        return 0;
    }

    if(typeof value === "number"){
        return value;
    }

    return String(value)
        .split("+")
        .reduce((sum, part) => sum + Number(part.trim() || 0), 0);

}

let students = [];


// Read Excel File

fetch("students.xlsx")

.then(response => response.arrayBuffer())

.then(data => {


    let workbook = XLSX.read(data, {
        type: "array"
    });


    let sheet = workbook.Sheets[workbook.SheetNames[0]];


    students = XLSX.utils.sheet_to_json(sheet);


    console.log(students);

});




// Search Result using REG NO

function searchResult(){


    let regNo = document.getElementById("reg").value;



    let student = students.find(
        s => s["REG NO"] == regNo
    );



    if(student){
        // Subject Total
        let dataMining = addMarks(student["DATA MINING"]);
        let python = addMarks(student["PYTHON"]);
        let or = addMarks(student["OR"]);
        let spm = addMarks(student["SPM"]);
        let dmLab = addMarks(student["DM LAB"]);
        let pythonLab = addMarks(student["PYTHON LAB"]);
        let webLab = addMarks(student["WEB LAB"]);
        let iot = addMarks(student["IOT"]);

        // Overall Total
        let total = dataMining + python + or + spm + dmLab + pythonLab + webLab + iot;

        // Percentage
        let percentage = total / 7.5;
        let overallStatus = total < 50 ? "FAIL" : "PASS";

        document.getElementById("result").innerHTML = `


        <h2>Result</h2>


        <h3>Name : ${student.NAME}</h3>


        <p><strong>Register Number :</strong> ${student["REG NO"]}</p>


        <hr>

        <div class="result-list">
            <div class="result-row"><span>DATA MINING</span><span><strong>${dataMining}</strong> <span class="status ${dataMining < 50 ? 'fail' : 'pass'}">${dataMining < 50 ? 'FAIL' : 'PASS'}</span></span></div>
            <div class="result-row"><span>PYTHON</span><span><strong>${python}</strong> <span class="status ${python < 50 ? 'fail' : 'pass'}">${python < 50 ? 'FAIL' : 'PASS'}</span></span></div>
            <div class="result-row"><span>OR</span><span><strong>${or}</strong> <span class="status ${or < 50 ? 'fail' : 'pass'}">${or < 50 ? 'FAIL' : 'PASS'}</span></span></div>
            <div class="result-row"><span>SPM</span><span><strong>${spm}</strong> <span class="status ${spm < 50 ? 'fail' : 'pass'}">${spm < 50 ? 'FAIL' : 'PASS'}</span></span></div>
            <div class="result-row"><span>DM LAB</span><span><strong>${dmLab}</strong> <span class="status ${dmLab < 50 ? 'fail' : 'pass'}">${dmLab < 50 ? 'FAIL' : 'PASS'}</span></span></div>
            <div class="result-row"><span>PYTHON LAB</span><span><strong>${pythonLab}</strong> <span class="status ${pythonLab < 50 ? 'fail' : 'pass'}">${pythonLab < 50 ? 'FAIL' : 'PASS'}</span></span></div>
            <div class="result-row"><span>WEB LAB</span><span><strong>${webLab}</strong> <span class="status ${webLab < 50 ? 'fail' : 'pass'}">${webLab < 50 ? 'FAIL' : 'PASS'}</span></span></div>
            <div class="result-row"><span>IOT</span><span><strong>${iot}</strong> <span class="status ${iot < 50 ? 'fail' : 'pass'}">${iot < 50 ? 'FAIL' : 'PASS'}</span></span></div>
        </div>
        <hr>

        <p class="percentage">
            <strong>Percentage :</strong> ${percentage.toFixed(2)}%
        </p>
        <p class="percentage">
            <strong>Overall Result :</strong> <span class="status ${overallStatus === 'FAIL' ? 'fail' : 'pass'}">${overallStatus}</span>
        </p>
        `;





    }

    else{


        document.getElementById("result").innerHTML =

        "❌ Register Number Not Found";


    }


}