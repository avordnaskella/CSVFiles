using IronXL;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace CSVFile
{
    public struct Person
    {
        public string fio;
        public char gender;
        public string birthday;
    }

    public class Class1
    {
        public static void WorkFile()
        {

            string fileName = @"\Users\User\Desktop\c#\CSVFile\CSVFile\practic.csv";
            var csv = WorkBook.LoadCSV(fileName);
            List<Person> people = new List<Person>(); // массив структур

            List<Person> peopleWoman = new List<Person>();
            List<Person> peopleMan = new List<Person>();
            List<Person> peopleMaria = new List<Person>();




            bool isFirstRow = true; // проверка наличия первой строки

            foreach (var row in csv.WorkSheets[0].Rows) //все строки в файле
            {
                if (isFirstRow)
                {
                    isFirstRow = false; // пропустили первую строку
                    continue;
                }

                var cells = row.ToArray(); //строка делаем из неё массив ячеек
                var person = new Person()
                {
                    fio = cells[0].StringValue,
                    gender = char.Parse(cells[1].StringValue),
                    birthday = cells[2].StringValue
                };
                people.Add(person);
            }
            foreach (var person in people)
            {
                Console.WriteLine($"ФИО: {person.fio} Пол: {person.gender} Дата рождения: {person.birthday}");

            }
            Console.WriteLine();
            foreach (var person in people)
            {
                if (person.gender == 'ж')
                {
                    peopleWoman.Add(person);
                }
                else
                {
                    peopleMan.Add(person);
                }
                if (Regex.IsMatch(person.fio, @"\w*Мария\w*"))
                {
                    peopleMaria.Add(person);
                }

            }

            foreach (var person in peopleWoman)
            {
                Console.WriteLine($"ФИО: {person.fio} Пол: {person.gender} Дата рождения: {person.birthday}");
            }
            Console.WriteLine();

            foreach (var person in peopleMan)
            {
                Console.WriteLine($"ФИО: {person.fio} Пол: {person.gender} Дата рождения: {person.birthday}");

            }
            Console.WriteLine();
            foreach (var person in peopleMaria)
            {
                Console.WriteLine($"ФИО: {person.fio} Пол: {person.gender} Дата рождения: {person.birthday}");
            }
            Console.WriteLine();
            var union = peopleWoman.Union(peopleMan); // объединение множеств 
            foreach (var person in union)
            {
                Console.WriteLine($"ФИО: {person.fio} Пол: {person.gender} Дата рождения: {person.birthday}");
            }
            Console.WriteLine();
            var intersect = peopleMaria.Intersect(peopleWoman); // пересечение
            foreach (var person in intersect)
            {
                Console.WriteLine($"ФИО: {person.fio} Пол: {person.gender} Дата рождения: {person.birthday}");
            }
            Console.WriteLine();
            var exept = peopleWoman.Except(peopleMaria); // разность
            foreach (var person in exept)
            {
                Console.WriteLine($"ФИО: {person.fio} Пол: {person.gender} Дата рождения: {person.birthday}");
            }


            WorkBook workbook = WorkBook.Create(ExcelFileFormat.XLSX); //создали новую книгу
            WorkSheet sheet = workbook.CreateWorkSheet("Students"); //создали новый лист

            //названия столбцов
            sheet["A1"].Value = "FIO";
            sheet["B1"].Value = "Gender";
            sheet["C1"].Value = "Birthday";

            for (int i = 0; i < peopleWoman.Count; i++)
            {
                sheet[$"A{i + 2}"].Value = peopleWoman[i].fio; // i + 2 для пропуска индекса и названия столбца
                sheet[$"B{i + 2}"].Value= peopleWoman[i].gender;
                sheet[$"C{i + 2}"].Value = peopleWoman[i].birthday;
            }
            workbook.SaveAsCsv("students.csv"); // сохраняем в csv формате

        }
    }
}
