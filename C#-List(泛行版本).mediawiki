Generic 泛型
泛型限制了P只能是同一個類型
設計list的作者留下的型別保留符號

在建立物件時，List<T>的T要換成實際要存入資料的型別
* 例如: List<int> 代表的是存放int行別資料的List，Generic會將List<T>的class與method裡面出現T的地方都換成int
** Add(T x) -> Add(int x)
** Remove(T x) -> Remove(int x)
基本使用
* list.Add(x)        :  新增一個物件
* list[pos]          :  取得位置pos上的值
* list.RemoveAt(pos) :  刪除在位置pos上的物件
* list.Count         :  取得現在有幾個物件
* list.Contains(x)   :  檢查使否有物件X
* list.Sort()        :  幫你照順序排好List<T>內存的物件，儲存資料必須接上IComparable

宣告物件

<source lang="csharp">
  List<int> list = new List<int>();
</source>


<source lang="csharp">
using system;
using System.Collections.Generic;
using System.Linq;
using System.Text;
namespace Demo
{
    class Worker
    {
       private String name;
       public Worker(String name)
       {
         this.name=name;
       }
       public override String ToString()
       {
         return "辦公大樓"+name;
       }
    }
}
</source>

<source lang="csharp">
using system;
using System.Collections.Generic;
using System.Linq;
using System.Text;
namespace Demo
{
    class Resident
    {
       private String name;
       public Resident(String name)
       {
         this.name=name;
       }
       public override String ToString()
       {
         return "住戶"+name;
       }
    }
}
</source>


<source lang="csharp">
using system;
using System.Collections.Generic;
using System.Linq;
using System.Text;
namespace Demo
{
    class Building<P>
    {
       List<P> people = new List<P>();
       public void Add(P person)
       {
         people.Add(person);
       }
       public override String ToString()
       {
         String output=  "這棟大樓有: \r\n";
         for (int i=0;i<people.Count;i++)
         {
            output+=peoplep[i].ToString() + "\r\n"
         }
         return output;
       }
    }
}
</source>


<source lang="csharp">
using system;
using System.Collections.Generic;
using System.Linq;
using System.Text;
namespace Demo
{
    private void button1_Click(object sender , EventArgs e)
    {
       Building<Worker> b = new Building<Worker>();
       b.Add(new Worker("小山貓"));
       b.Add(new Worker("大山貓"));
       b.Add(new Resident("大山貓")); //這句話不行
       MessageBox.Show(b.ToString());
    }
}
</source>