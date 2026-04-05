console.log("JS chạy");
class sinhVien{
    constructor(order, id, name){
        this.order = order;
        this.id = id;
        this.name = name;
        this.coursePeriod = this.id.substring(0,2);
        this.faculty = this.findFaculty();
        this.email = this.emailGeneration();

    }
    name_split(){
        let email="";
        let start = 0;
        for (let index = this.name.length-1; index >= 0; index--) {
            if(this.name[index] == ' '){
                start = index;
                for (let i = start + 1; i < this.name.length; i++) {
                    email += this.name[i];
                }
                break;
            }
        }
            
        for (let index = 0; index < this.name.length; index++) {
            if(index == 0){
                email += this.name[index];
            }
            if(this.name[index]==' ' && index < start){
                email += this.name[index+1];
            }
        } 
        email = email.toLowerCase();
        return email;
    }
    emailGeneration(){
        let email=this.name_split();
        email += "."+this.id+"@hvnh.edu.vn";
        return email;
    }
    findFaculty(){
        let facultyId = this.id.substring(3,6);
        switch (facultyId) {
            case "401":
                return "Ngân hàng"; 
            case "402":
                return "Kế toán và kiểm toán";
            case "403":
                return "Quản trị kinh doanh";
            case "404":
                return "Công nghệ thông tin và kinh tế số";
            case "405":
                return "Kinh doanh quốc tế";
            case "406":
                return "Luật";
            case "407":
                return "Kinh tế";
            case "408":
                return "Khoa học dữ liệu";
            case "751":
                return "Ngôn ngữ";
            default:
                return "Không xác định";
        }
    }
}
document.getElementById("fileInput").addEventListener("change", async (e) => {
    const file = e.target.files[0];
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await file.arrayBuffer());;
    const ws = wb.worksheets[0];

    let DSSV = [];
    ws.eachRow((row, rowNumber) => {
        if(rowNumber == 1) return;
        let order = row.getCell(1).value;
        let id = row.getCell(2).value;
        let name = row.getCell(3).value;
        let sv = new sinhVien(order, id, name);
        DSSV.push(sv);
    });
    const tbody = document.querySelector('#DSSV tbody');
    tbody.innerHTML = "";
    DSSV.forEach(sv => {
        let row =`
            <tr>
                <td>${sv.order}</td>
                <td>${sv.id}</td>
                <td>${sv.name}</td>
                <td>${sv.coursePeriod}</td>
                <td>${sv.faculty}</td>
                <td>${sv.email}</td>
            </tr>
        `;
        tbody.innerHTML += row;
    });
    document.getElementById("DSSV").style.display = "table";
});