package com.example;

import lombok.Data;

// 父类
@Data
class Father {
    protected String name;
}

// 子类
@Data
class Son extends Father {
    // 这里不是覆写！是重新定义了一个同名变量
    protected String name;
}
// 子类
@Data
class Daughter extends Father {
    // 这里不是覆写！是重新定义了一个同名变量
    protected String name;
}

public class Test {
    public static void main(String[] args) {
       
        // 方案2: 多态 - 子类对象赋值给父类引用
        Father f = new Son();  // 向上转型（自动）
        f.setName("多态示例");
        System.out.println("父类引用 name: " + f.getName());
        
        // 向下转型 - 只有当对象本身就是子类实例时才允许
        Daughter d = (Daughter) f;       // ✅ 正确！f 实际指向的是 Son 对象
        System.out.println("转换后 name: " + d.getName());
        

    }
}
