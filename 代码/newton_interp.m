function yi=newton_interp(x,y,xi)
% Newton 插值（差商表）：求插值多项式在 xi 处的值
% 输入：x - 插值节点向量，y - 节点处函数值向量，xi - 待求点
% 输出：yi - 插值结果
n=length(x);
A=zeros(n,n);
A(:,1)=y(:);
% 构造差商表，使 A(i,i)=f[x0,x1,...,x(i-1)]
for j=2:n
    for i=j:n
        A(i,j)=(A(i,j-1)-A(i-1,j-1))/(x(i)-x(i-j+1));
    end
end
% 计算 Newton 插值
s=0;
for i=1:n
    t=1;
    for k=1:i-1
        t=t*(xi-x(k));
    end
    s=s+A(i,i)*t;
end
yi=s;
end
