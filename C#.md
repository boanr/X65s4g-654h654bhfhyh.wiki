1*2+2*3+3*4+n*(n+1)

第一種方式

<source lang="csharp">

using System;

class Program
{
    static void Main()
    {
        int n = 5; // You can set 'n' to any desired value
        int sum = 0;

        for (int i = 1; i <= n; i++)
        {
            sum += i * (i + 1);
        }

        Console.WriteLine("The sum is: " + sum);
    }
}

</source>

第二種方式

<source lang="csharp">
using System;
class Program
{
    static void Main()
    {
        int n = 5; // Set the value of 'n' as needed
        int result = CalculateSum(n);
        Console.WriteLine("The sum is: " + result);
    }

    static int CalculateSum(int n)
    {
        if (n == 1)
        {
            return 1 * (1 + 1); // Base case
        }
        else
        {
            return n * (n + 1) + CalculateSum(n - 1); // Recursive case
        }
    }
}


</source>