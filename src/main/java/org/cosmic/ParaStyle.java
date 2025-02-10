package org.cosmic;

public class ParaStyle {
    // 声明 String 类型的属性 color
    private String color;
    // 声明 boolean 类型的属性 bold
    private boolean isBold;
    // 声明 int 类型的属性 size
    private int size;
    // 声明 String 类型的属性 fontFamily
    private String fontFamily;

    // 无参构造方法
    public ParaStyle() {
    }

    // 带参数的构造方法
    public ParaStyle(String color, boolean isBold, int size,String fontFamily) {
        this.color = color;
        this.isBold = isBold;
        this.size = size;
        this.fontFamily = fontFamily;
    }

    // color 属性的访问器方法
    public String getColor() {
        return color;
    }

    // color 属性的修改器方法
    public void setColor(String color) {
        this.color = color;
    }

    // isBold 属性的访问器方法
    public boolean isBold() {
        return isBold;
    }

    // isBold 属性的修改器方法
    public void setBold(boolean bold) {
        isBold = bold;
    }

    // size 属性的访问器方法
    public int getSize() {
        return size;
    }

    // size 属性的修改器方法
    public void setSize(int size) {
        this.size = size;
    }

    // fontFamily 属性的访问器方法
    public String getFontFamily() {
        return fontFamily;
    }

    // fontFamily 属性的修改器方法
    public void setFontFamily(String fontFamily) {
        this.fontFamily = fontFamily;
    }

    @Override
    public String toString() {
        return "ParaStyle{" +
                "color='" + color + '\'' +
                ", isBold=" + isBold +
                ", size=" + size +
                ", fontFamily=" + fontFamily +
                '}';
    }


}