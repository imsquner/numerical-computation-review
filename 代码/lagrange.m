function yi=lagrange(x,y,xi)
% Lagrange 插值：求 n 次插值多项式在 xi 处的值
% 输入：x - 插值节点向量，y - 节点处函数值向量，xi - 待求点
% 输出：yi - 插值结果
n=length(x);
yi=0;
for i=1:n
    li=1;
    for j=1:n
        if i~=j
            li=li*(xi-x(j))/(x(i)-x(j));
        end
    end
    yi=yi+y(i)*li;
end
end
