package com.example.model;



import lombok.AllArgsConstructor;
import lombok.Data;
import lombok.NoArgsConstructor;

import java.math.BigDecimal;
import java.time.LocalDate;

import cn.hutool.core.annotation.Alias;


/**
 * 强茂交期数据属性，对应 Excel 采购未交明细列。
 */
@Data
@NoArgsConstructor
@AllArgsConstructor
public class QiangMaoOrder {
    
    @Alias("订单编号")
    protected String orderNo;

    @Alias("单位名称")
    protected String unitName;

    @Alias("物料号")
    private String materialNo;

    @Alias("未完成数量")
    protected BigDecimal unfinishedQuantity;
    
    @Alias("单位")
    protected String unit;

    @Alias("預進日期")
    private LocalDate expectedArrivalDate;
    
    @Alias("交期回复")
    protected LocalDate deliveryDateReply;

    @Alias("交期回复更新")
    protected LocalDate latestDeliveryDate;

    @Alias("备注")
    protected String remarks;

    @Alias("完成数量")
    protected BigDecimal completedQuantity;

    @Alias("订货数量")
    protected BigDecimal orderQuantity;

    @Alias("订货含税K单价")
    protected BigDecimal orderTaxIncludedUnitPrice;

    @Alias("未完成金额")
    protected BigDecimal unfinishedAmount;

    @Alias("客户")
    protected String customer;
}